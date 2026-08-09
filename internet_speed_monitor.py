#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
پایشگر کیفیت اینترنت
---------------------
یک برنامه دسکتاپی با رابط گرافیکی که سرعت اینترنت (دانلود، آپلود، پینگ) را
تست می‌کند، تاریخچه را در یک فایل SQLite ذخیره می‌کند، نمودار زنده رسم
می‌کند و روند بهتر یا بدتر شدن کیفیت اینترنت را محاسبه و نمایش می‌دهد.

امکانات:
- تست دستی و پایش خودکار در بازه‌های زمانی قابل تنظیم
- پنل آمار (میانگین، کمترین، بیشترین، انحراف معیار)
- هشدار افت سرعت زیر آستانه‌ی تعیین‌شده
- فیلتر تاریخچه بر اساس بازه‌ی زمانی
- خروجی تاریخچه به فایل CSV / Excel

نویسنده: کیوان عدیلی
"""

import sqlite3
import threading
import queue
import datetime
import time
import os
import sys
import csv
import statistics
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import numpy as np

try:
    import speedtest
except ImportError:
    speedtest = None

try:
    from openpyxl import Workbook
except ImportError:
    Workbook = None

# ---------------------------------------------------------------------------
# رنگ‌بندی (تم تیره / مشکی)
# ---------------------------------------------------------------------------
BG = "#0a0a0a"
BG_CARD = "#141414"
BG_CARD2 = "#1c1c1c"
FG = "#f2f2f2"
FG_DIM = "#9a9a9a"
ACCENT = "#00e5a0"
ACCENT2 = "#00b8d9"
WARN = "#ffb020"
BAD = "#ff4d4d"
GOOD = "#00e5a0"
BORDER = "#2a2a2a"

FONT_TITLE = ("Segoe UI", 20, "bold")
FONT_H2 = ("Segoe UI", 12, "bold")
FONT_BODY = ("Segoe UI", 11)
FONT_BIG = ("Segoe UI", 26, "bold")
FONT_SMALL = ("Segoe UI", 9)

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "speed_history.db")

INTERVALS = {"خاموش": 0, "۱۵ دقیقه": 900, "۳۰ دقیقه": 1800, "۱ ساعت": 3600, "۳ ساعت": 10800}
RANGES = ["همه", "امروز", "۷ روز اخیر", "۳۰ روز اخیر"]


# ---------------------------------------------------------------------------
# لایه‌ی داده
# ---------------------------------------------------------------------------
class HistoryDB:
    def __init__(self, path=DB_PATH):
        self.path = path
        self._init_db()

    def _connect(self):
        return sqlite3.connect(self.path)

    def _init_db(self):
        with self._connect() as con:
            con.execute(
                """
                CREATE TABLE IF NOT EXISTS history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    ts TEXT NOT NULL,
                    download REAL NOT NULL,
                    upload REAL NOT NULL,
                    ping REAL NOT NULL,
                    server TEXT
                )
                """
            )

    def add(self, download, upload, ping, server=""):
        with self._connect() as con:
            con.execute(
                "INSERT INTO history (ts, download, upload, ping, server) VALUES (?,?,?,?,?)",
                (datetime.datetime.now().isoformat(timespec="seconds"), download, upload, ping, server),
            )

    def all(self, cutoff=None):
        with self._connect() as con:
            if cutoff is None:
                cur = con.execute("SELECT ts, download, upload, ping FROM history ORDER BY id ASC")
            else:
                cur = con.execute(
                    "SELECT ts, download, upload, ping FROM history WHERE ts >= ? ORDER BY id ASC",
                    (cutoff,),
                )
            return cur.fetchall()

    def clear(self):
        with self._connect() as con:
            con.execute("DELETE FROM history")


# ---------------------------------------------------------------------------
# محاسبه‌ی روند
# ---------------------------------------------------------------------------
def compute_trend(rows, recent_n=5):
    """
    rows: لیست تاپل‌های (ts, download, upload, ping) به ترتیب زمانی
    خروجی: دیکشنری شامل وضعیت، درصد تغییر و شیب خط روند
    """
    if len(rows) < 4:
        return {
            "status": "insufficient",
            "label": "روند: داده کافی برای تشخیص روند نیست",
            "color": FG_DIM,
            "pct_change": None,
            "slope": None,
        }

    downloads = np.array([r[1] for r in rows], dtype=float)
    n = len(downloads)
    recent_n = min(recent_n, n // 2)
    recent_n = max(recent_n, 2)

    recent_avg = downloads[-recent_n:].mean()
    older_avg = downloads[:-recent_n].mean()

    pct_change = ((recent_avg - older_avg) / older_avg) * 100 if older_avg else 0

    # شیب خط روند با رگرسیون خطی ساده روی کل تاریخچه
    x = np.arange(n)
    slope, _intercept = np.polyfit(x, downloads, 1)

    threshold = 8.0  # درصد تغییر معنادار
    if pct_change <= -threshold:
        status, label, color = "worse", "روند: رو به ضعیف‌تر شدن ⤵", BAD
    elif pct_change >= threshold:
        status, label, color = "better", "روند: رو به بهبود ⤴", GOOD
    else:
        status, label, color = "stable", "روند: نسبتاً پایدار ⟷", WARN

    return {
        "status": status,
        "label": label,
        "color": color,
        "pct_change": pct_change,
        "slope": slope,
    }


# ---------------------------------------------------------------------------
# اجرای تست سرعت در ترد جدا (برای جلوگیری از قفل شدن رابط کاربری)
# ---------------------------------------------------------------------------
def run_speedtest(result_queue: queue.Queue):
    if speedtest is None:
        result_queue.put(("error", "کتابخانه speedtest-cli نصب نیست."))
        return
    try:
        st = speedtest.Speedtest(secure=True)
        st.get_best_server()
        st.download()
        st.upload()
        res = st.results.dict()
        download_mbps = res["download"] / 1_000_000
        upload_mbps = res["upload"] / 1_000_000
        ping_ms = res["ping"]
        server_name = res.get("server", {}).get("name", "")
        result_queue.put(("ok", (download_mbps, upload_mbps, ping_ms, server_name)))
    except Exception as e:
        result_queue.put(("error", str(e)))


# ---------------------------------------------------------------------------
# رابط کاربری اصلی
# ---------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("پایشگر کیفیت اینترنت")
        self.geometry("1140x900")
        self.minsize(1020, 800)
        self.configure(bg=BG)

        self.db = HistoryDB()
        self.result_queue = queue.Queue()
        self.testing = False
        self.last_test_monotonic = time.monotonic()
        self._current_auto = False

        self.interval_var = tk.StringVar(value="خاموش")
        self.range_var = tk.StringVar(value="همه")
        self.alert_enabled = tk.BooleanVar(value=False)
        self.threshold_var = tk.DoubleVar(value=5.0)

        self._build_style()
        self._build_layout()
        self._refresh_from_db()
        self.after(1000, self._auto_loop)

    # ---------------------------------------------------------------- style
    def _build_style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame", background=BG)
        style.configure(
            "Accent.TButton",
            background=ACCENT,
            foreground="#00140d",
            font=FONT_H2,
            padding=10,
            borderwidth=0,
        )
        style.map("Accent.TButton", background=[("active", "#03ffbf"), ("disabled", "#2a2a2a")])
        style.configure(
            "Ghost.TButton",
            background=BG_CARD2,
            foreground=FG_DIM,
            font=FONT_SMALL,
            padding=6,
            borderwidth=0,
        )
        style.map("Ghost.TButton", background=[("active", "#262626")])
        style.configure(
            "TCombobox",
            fieldbackground=BG_CARD2,
            background=BG_CARD2,
            foreground=FG,
            arrowcolor=FG_DIM,
            bordercolor=BORDER,
            lightcolor=BG_CARD2,
            darkcolor=BG_CARD2,
            padding=4,
        )
        style.map("TCombobox", fieldbackground=[("readonly", BG_CARD2)])

    # --------------------------------------------------------------- layout
    def _build_layout(self):
        # عنوان
        header = tk.Frame(self, bg=BG)
        header.pack(fill="x", padx=24, pady=(18, 8))

        tk.Label(header, text="پایشگر کیفیت اینترنت", bg=BG, fg=FG, font=FONT_TITLE).pack(side="right")
        self.status_dot = tk.Canvas(header, width=14, height=14, bg=BG, highlightthickness=0)
        self.status_dot.pack(side="left", padx=(0, 8), pady=4)
        self._draw_dot(FG_DIM)
        self.status_label = tk.Label(header, text="آماده", bg=BG, fg=FG_DIM, font=FONT_SMALL)
        self.status_label.pack(side="left")

        # نوار هشدار افت سرعت (به‌صورت پیش‌فرض خالی/مخفی)
        self.alert_box = tk.Frame(self, bg=BG)
        self.alert_box.pack(fill="x", padx=24, pady=(0, 8))
        self.alert_banner = tk.Label(
            self.alert_box, text="", bg=BAD, fg="#ffffff", font=FONT_H2, padx=12, pady=6
        )

        # کارت‌های بالا: نتایج فعلی
        top = tk.Frame(self, bg=BG)
        top.pack(fill="x", padx=24, pady=6)

        self.card_download = self._stat_card(top, "دانلود (Mbps)", "--")
        self.card_upload = self._stat_card(top, "آپلود (Mbps)", "--")
        self.card_ping = self._stat_card(top, "پینگ (ms)", "--")
        for c in (self.card_download, self.card_upload, self.card_ping):
            c["frame"].pack(side="right", padx=8, fill="both", expand=True)

        # کارت روند
        trend_card = tk.Frame(self, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1)
        trend_card.pack(fill="x", padx=24, pady=10)
        inner = tk.Frame(trend_card, bg=BG_CARD)
        inner.pack(fill="x", padx=18, pady=14)

        self.trend_title = tk.Label(inner, text="روند: داده کافی نیست", bg=BG_CARD, fg=FG_DIM, font=FONT_H2)
        self.trend_title.pack(side="right")
        self.trend_detail = tk.Label(inner, text="", bg=BG_CARD, fg=FG_DIM, font=FONT_SMALL)
        self.trend_detail.pack(side="right", padx=14)

        # پنل آمار
        stats_frame = tk.Frame(self, bg=BG)
        stats_frame.pack(fill="x", padx=24, pady=(0, 8))
        self.stats_dl = self._stat_mini(stats_frame, "دانلود (Mbps)")
        self.stats_ul = self._stat_mini(stats_frame, "آپلود (Mbps)")
        self.stats_pg = self._stat_mini(stats_frame, "پینگ (ms)")
        for s in (self.stats_dl, self.stats_ul, self.stats_pg):
            s["frame"].pack(side="right", padx=8, fill="both", expand=True)

        # نوار کنترل‌ها
        controls = tk.Frame(self, bg=BG)
        controls.pack(fill="x", padx=24, pady=(0, 10))

        right = tk.Frame(controls, bg=BG)
        right.pack(side="right")

        tk.Label(right, text="پایش خودکار:", bg=BG, fg=FG_DIM, font=FONT_BODY).pack(side="right", padx=(8, 0))
        self.interval_cb = ttk.Combobox(
            right, textvariable=self.interval_var, values=list(INTERVALS.keys()), state="readonly", width=10
        )
        self.interval_cb.pack(side="right")
        self.interval_cb.bind("<<ComboboxSelected>>", self._on_interval_change)
        self.test_btn = ttk.Button(right, text="▶  تست جدید", style="Accent.TButton", command=self.start_test)
        self.test_btn.pack(side="right", padx=(0, 14))

        left = tk.Frame(controls, bg=BG)
        left.pack(side="left")

        tk.Label(left, text="فیلتر تاریخچه:", bg=BG, fg=FG_DIM, font=FONT_BODY).pack(side="left", padx=(0, 6))
        self.range_cb = ttk.Combobox(left, textvariable=self.range_var, values=RANGES, state="readonly", width=10)
        self.range_cb.pack(side="left")
        self.range_cb.bind("<<ComboboxSelected>>", lambda e: self._refresh_from_db())
        clear_btn = ttk.Button(left, text="پاک کردن تاریخچه", style="Ghost.TButton", command=self.clear_history)
        clear_btn.pack(side="left", padx=6)
        csv_btn = ttk.Button(left, text="خروجی CSV", style="Ghost.TButton", command=self.export_csv)
        csv_btn.pack(side="left", padx=(0, 6))
        xlsx_btn = ttk.Button(left, text="خروجی Excel", style="Ghost.TButton", command=self.export_xlsx)
        xlsx_btn.pack(side="left")

        # هشدار افت سرعت
        alert_frame = tk.Frame(self, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1)
        alert_frame.pack(fill="x", padx=24, pady=(0, 10))
        inner = tk.Frame(alert_frame, bg=BG_CARD)
        inner.pack(fill="x", padx=18, pady=8)

        self.alert_chk = tk.Checkbutton(
            inner,
            text="هشدار افت سرعت",
            variable=self.alert_enabled,
            command=self._toggle_alert_entry,
            bg=BG_CARD, fg=FG, selectcolor=BG_CARD2,
            activebackground=BG_CARD, activeforeground=FG,
            font=FONT_BODY, highlightthickness=0,
        )
        self.alert_chk.pack(side="right")
        self.alert_entry = tk.Entry(
            inner, textvariable=self.threshold_var, width=8, bg=BG_CARD2, fg=FG,
            insertbackground=FG, relief="flat", justify="center", font=FONT_BODY, state="disabled",
        )
        self.alert_entry.pack(side="right", padx=(8, 0))
        tk.Label(inner, text="Mbps:", bg=BG_CARD, fg=FG_DIM, font=FONT_BODY).pack(side="right", padx=(2, 0))

        # نمودار
        chart_card = tk.Frame(self, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1)
        chart_card.pack(fill="both", expand=True, padx=24, pady=(0, 20))

        plt.style.use("dark_background")
        self.fig, self.ax = plt.subplots(figsize=(8, 3.4), dpi=100)
        self.fig.patch.set_facecolor(BG_CARD)
        self.ax.set_facecolor(BG_CARD)
        self.canvas = FigureCanvasTkAgg(self.fig, master=chart_card)
        self.canvas.get_tk_widget().pack(fill="both", expand=True, padx=10, pady=10)

    def _stat_card(self, parent, title, value):
        frame = tk.Frame(parent, bg=BG_CARD, highlightbackground=BORDER, highlightthickness=1)
        inner = tk.Frame(frame, bg=BG_CARD)
        inner.pack(padx=16, pady=14)
        title_lbl = tk.Label(inner, text=title, bg=BG_CARD, fg=FG_DIM, font=FONT_BODY)
        title_lbl.pack(anchor="center")
        value_lbl = tk.Label(inner, text=value, bg=BG_CARD, fg=ACCENT2, font=FONT_BIG)
        value_lbl.pack(anchor="center")
        return {"frame": frame, "value": value_lbl, "title": title_lbl}

    def _stat_mini(self, parent, title):
        frame = tk.Frame(parent, bg=BG_CARD2, highlightbackground=BORDER, highlightthickness=1)
        inner = tk.Frame(frame, bg=BG_CARD2)
        inner.pack(padx=14, pady=8, fill="both", expand=True)
        tk.Label(inner, text=title, bg=BG_CARD2, fg=FG_DIM, font=FONT_SMALL).pack(anchor="center")
        info_lbl = tk.Label(inner, text="داده‌ای نیست", bg=BG_CARD2, fg=FG, font=FONT_SMALL, justify="right")
        info_lbl.pack(anchor="center", pady=(4, 0))
        return {"frame": frame, "info": info_lbl}

    def _draw_dot(self, color):
        self.status_dot.delete("all")
        self.status_dot.create_oval(2, 2, 12, 12, fill=color, outline="")

    # -------------------------------------------------------------- actions
    def start_test(self, auto=False):
        if self.testing:
            return
        if speedtest is None:
            if not auto:
                messagebox.showerror(
                    "خطا", "کتابخانه speedtest-cli نصب نیست.\nبا دستور زیر نصب کنید:\npip install speedtest-cli"
                )
            return
        self._current_auto = auto
        self.testing = True
        self.test_btn.state(["disabled"])
        self.status_label.config(text="در حال تست... ممکن است کمی طول بکشد", fg=WARN)
        self._draw_dot(WARN)

        t = threading.Thread(target=run_speedtest, args=(self.result_queue,), daemon=True)
        t.start()
        self.after(300, self._poll_result)

    def _auto_loop(self):
        interval = INTERVALS.get(self.interval_var.get(), 0)
        if interval > 0 and not self.testing:
            now = time.monotonic()
            if now - self.last_test_monotonic >= interval:
                self.last_test_monotonic = now
                self.start_test(auto=True)
        self.after(1000, self._auto_loop)

    def _on_interval_change(self, event=None):
        interval = INTERVALS.get(self.interval_var.get(), 0)
        if interval > 0:
            self.status_label.config(
                text=f"پایش خودکار فعال است (هر {self.interval_var.get()})", fg=ACCENT2
            )
            self._draw_dot(ACCENT2)
        else:
            self.status_label.config(text="آماده", fg=FG_DIM)
            self._draw_dot(FG_DIM)

    def _poll_result(self):
        try:
            kind, payload = self.result_queue.get_nowait()
        except queue.Empty:
            self.after(300, self._poll_result)
            return

        self.testing = False
        self.test_btn.state(["!disabled"])

        if kind == "error":
            self.status_label.config(text=f"خطا: {payload}", fg=BAD)
            self._draw_dot(BAD)
            if not self._current_auto:
                messagebox.showerror("خطا در تست", payload)
            return

        download_mbps, upload_mbps, ping_ms, server_name = payload
        self.db.add(download_mbps, upload_mbps, ping_ms, server_name)
        self.status_label.config(text="تست با موفقیت انجام شد", fg=GOOD)
        self._draw_dot(GOOD)
        self.last_test_monotonic = time.monotonic()
        self._check_alert(download_mbps)
        self._refresh_from_db()

    def _check_alert(self, download):
        threshold = None
        if self.alert_enabled.get():
            try:
                threshold = float(self.threshold_var.get())
            except (tk.TclError, ValueError):
                threshold = None
        if threshold is not None and download < threshold:
            self.alert_banner.config(
                text=f"⚠ هشدار افت سرعت: دانلود {download:.1f} Mbps پایین‌تر از حد {threshold:.1f} Mbps است"
            )
            self.alert_banner.pack(fill="x")
            self.status_label.config(text="افت سرعت نسبت به حد تعیین‌شده", fg=BAD)
            self._draw_dot(BAD)
            if not self._current_auto:
                messagebox.showwarning(
                    "هشدار افت سرعت",
                    f"سرعت دانلود ({download:.1f} Mbps) از حد تعیین‌شده ({threshold:.1f} Mbps) کمتر است!",
                )
        else:
            self.alert_banner.pack_forget()

    def _toggle_alert_entry(self):
        self.alert_entry.config(state="normal" if self.alert_enabled.get() else "disabled")

    def clear_history(self):
        if messagebox.askyesno("پاک کردن تاریخچه", "آیا مطمئن هستید که می‌خواهید تمام تاریخچه پاک شود؟"):
            self.db.clear()
            self._refresh_from_db()

    # -------------------------------------------------------------- export
    def _cutoff(self):
        key = self.range_var.get()
        now = datetime.datetime.now()
        if key == "امروز":
            return now.replace(hour=0, minute=0, second=0, microsecond=0).isoformat()
        if key == "۷ روز اخیر":
            return (now - datetime.timedelta(days=7)).isoformat(timespec="seconds")
        if key == "۳۰ روز اخیر":
            return (now - datetime.timedelta(days=30)).isoformat(timespec="seconds")
        return None

    def _current_rows(self):
        return self.db.all(self._cutoff())

    def export_csv(self):
        rows = self._current_rows()
        if not rows:
            messagebox.showinfo("خروجی", "داده‌ای برای خروجی وجود ندارد.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            initialfile="speed_history.csv",
        )
        if not path:
            return
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["timestamp", "download_mbps", "upload_mbps", "ping_ms"])
                w.writerows(rows)
            messagebox.showinfo("خروجی", f"خروجی با موفقیت ذخیره شد:\n{path}")
        except Exception as e:
            messagebox.showerror("خطا", str(e))

    def export_xlsx(self):
        if Workbook is None:
            messagebox.showerror(
                "خطا", "کتابخانه openpyxl نصب نیست.\nبا دستور زیر نصب کنید:\npip install openpyxl"
            )
            return
        rows = self._current_rows()
        if not rows:
            messagebox.showinfo("خروجی", "داده‌ای برای خروجی وجود ندارد.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="speed_history.xlsx",
        )
        if not path:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "speed_history"
            ws.append(["timestamp", "download_mbps", "upload_mbps", "ping_ms"])
            for r in rows:
                ws.append(list(r))
            wb.save(path)
            messagebox.showinfo("خروجی", f"خروجی با موفقیت ذخیره شد:\n{path}")
        except Exception as e:
            messagebox.showerror("خطا", str(e))

    # -------------------------------------------------------------- refresh
    def _refresh_from_db(self):
        rows = self._current_rows()

        if rows:
            _ts, dl, ul, pg = rows[-1]
            self.card_download["value"].config(text=f"{dl:.1f}")
            self.card_upload["value"].config(text=f"{ul:.1f}")
            self.card_ping["value"].config(text=f"{pg:.0f}")
        else:
            self.card_download["value"].config(text="--")
            self.card_upload["value"].config(text="--")
            self.card_ping["value"].config(text="--")

        trend = compute_trend(rows)
        self.trend_title.config(text=trend["label"], fg=trend["color"])
        if trend["pct_change"] is not None:
            detail = f"تغییر میانگین دانلود: {trend['pct_change']:+.1f}٪   |   شیب روند: {trend['slope']:+.2f} Mbps/تست"
        else:
            detail = "برای تشخیص روند حداقل به ۴ تست نیاز است."
        self.trend_detail.config(text=detail)

        self._update_stats(rows)
        self._draw_chart(rows)

    def _update_stats(self, rows):
        if not rows:
            for s in (self.stats_dl, self.stats_ul, self.stats_pg):
                s["info"].config(text="داده‌ای نیست")
            return
        dl = [r[1] for r in rows]
        ul = [r[2] for r in rows]
        pg = [r[3] for r in rows]
        labels = [
            (self.stats_dl, dl),
            (self.stats_ul, ul),
            (self.stats_pg, pg),
        ]
        for card, values in labels:
            card["info"].config(
                text=(
                    f"تعداد: {len(values)} | میانگین: {statistics.mean(values):.2f}\n"
                    f"کمترین: {min(values):.2f} | بیشترین: {max(values):.2f}\n"
                    f"انحراف معیار: {statistics.pstdev(values):.2f}"
                )
            )

    def _draw_chart(self, rows):
        self.ax.clear()
        self.ax.set_facecolor(BG_CARD)

        if not rows:
            self.ax.text(
                0.5, 0.5, "هنوز داده‌ای ثبت نشده — دکمه «تست جدید» را بزنید",
                ha="center", va="center", color=FG_DIM, fontsize=11, transform=self.ax.transAxes,
            )
            self.ax.set_xticks([])
            self.ax.set_yticks([])
            self.canvas.draw()
            return

        x = list(range(1, len(rows) + 1))
        dl = [r[1] for r in rows]
        ul = [r[2] for r in rows]
        pg = [r[3] for r in rows]

        self.ax.plot(x, dl, color=ACCENT, marker="o", markersize=3, linewidth=2, label="دانلود (Mbps)")
        self.ax.plot(x, ul, color=ACCENT2, marker="o", markersize=3, linewidth=1.6, label="آپلود (Mbps)")

        ax2 = self.ax.twinx()
        ax2.plot(x, pg, color=WARN, marker="o", markersize=3, linewidth=1.2, linestyle="--", label="پینگ (ms)")
        ax2.set_facecolor(BG_CARD)
        ax2.tick_params(colors=FG_DIM)
        ax2.spines["top"].set_visible(False)

        # خط روند دانلود
        if len(dl) >= 2:
            z = np.polyfit(x, dl, 1)
            trend_line = np.poly1d(z)
            self.ax.plot(x, trend_line(x), color="#ffffff", linewidth=1, linestyle=":", alpha=0.5, label="خط روند")

        self.ax.set_xlabel("شماره‌ی تست", color=FG_DIM, fontsize=9)
        self.ax.tick_params(colors=FG_DIM)
        for spine in self.ax.spines.values():
            spine.set_color(BORDER)
        for spine in ax2.spines.values():
            spine.set_color(BORDER)

        lines1, labels1 = self.ax.get_legend_handles_labels()
        lines2, labels2 = ax2.get_legend_handles_labels()
        legend = self.ax.legend(
            lines1 + lines2, labels1 + labels2,
            loc="upper left", facecolor=BG_CARD2, edgecolor=BORDER, labelcolor=FG, fontsize=8,
        )

        self.fig.tight_layout()
        self.canvas.draw()


if __name__ == "__main__":
    if sys.platform.startswith("linux") and not os.environ.get("DISPLAY"):
        print("این برنامه به محیط گرافیکی (DISPLAY) نیاز دارد.")
        sys.exit(1)
    app = App()
    app.mainloop()
