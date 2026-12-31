#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
داشبورد گرافیکی استخراج کارتابل فرمانداری
پنجره جدا از CMD. مرورگر Edge را باز می‌کند، جدول را صفحه‌به‌صفحه می‌خواند و اکسل می‌سازد.
"""

import os
import sys
import datetime
import threading
import queue
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

if (
    getattr(sys, "abiflags", "") == "t"
    or sys.executable.lower().endswith("t.exe")
    or "free-threading" in sys.version.lower()
):
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "پایتون ناسازگار",
        "این پایتون free-threaded است و Playwright روی آن کار نمی‌کند.\n"
        "از پایتون معمولی 3.12 استفاده کنید.",
    )
    raise SystemExit(1)

from openpyxl import Workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout

LOGIN_URL = "https://marz.taarco.ir/default"
TARGET_URL = "https://marz.tpo.ir/confirmKolbari"
PAGE_WAIT_MS = 2500
MAX_PAGES = 1000
SAVE_EVERY_N_PAGES = 10
PROFILE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "edge_profile")

COLUMNS = [
    "نام",
    "نام خانوادگی",
    "کد ملی",
    "نام پدر",
    "نرخ محاسبه شده",
    "نام کارگزار",
    "استان",
    "شهرستان",
    "بخش",
    "دهستان",
    "روستا",
    "وضعیت پرداختی",
]

EXTRACT_JS = """
() => {
    const results = [];
    const selectors = [
        '.k-grid-content tbody tr',
        'table tbody tr',
        '.k-grid tbody tr',
        'tr'
    ];
    let rows = [];
    for (const sel of selectors) {
        rows = document.querySelectorAll(sel);
        if (rows.length > 2) break;
    }
    rows.forEach(tr => {
        const cells = Array.from(tr.querySelectorAll('td'))
            .map(td => td.innerText.trim())
            .filter(text => text.length > 0);
        if (cells.length >= 6 && !cells[0].includes('فیلتر')) {
            results.push(cells);
        }
    });
    return results;
}
"""


def map_to_columns(raw_cells):
    data = {}
    clean = [
        c
        for c in raw_cells
        if c and c not in ("تایید پرداخت", "عدم تایید پرداخت", "بررسی شده", "بررسی نشده")
    ]
    status = ""
    for c in raw_cells:
        if "بررسی" in c:
            status = c
            break
    remaining = [c for c in clean if "بررسی" not in c]
    for i, col in enumerate(COLUMNS):
        if col == "وضعیت پرداختی":
            data[col] = status
        else:
            data[col] = remaining[i] if i < len(remaining) else ""
    return data


def save_to_excel(all_data, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "kolbari"
    ws.append(COLUMNS)
    for rec in all_data:
        ws.append([rec.get(col, "") for col in COLUMNS])
    wb.save(path)
    return path


class App:
    def __init__(self, root):
        self.root = root
        self.root.title("کارتابل فرماندار - استخراج اکسل")
        self.root.geometry("820x640")
        self.root.minsize(760, 560)
        self.root.configure(bg="#0f172a")

        self.events = queue.Queue()
        self.stop_flag = threading.Event()
        self.worker = None
        self.browser = None
        self.page = None
        self.playwright = None

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#0f172a")
        style.configure("TLabel", background="#0f172a", foreground="#e2e8f0", font=("Tahoma", 10))
        style.configure("Title.TLabel", background="#0f172a", foreground="#38bdf8", font=("Tahoma", 16, "bold"))
        style.configure("TButton", font=("Tahoma", 10), padding=8)
        style.configure("Accent.TButton", font=("Tahoma", 10, "bold"))
        style.configure("TEntry", font=("Tahoma", 10))
        style.configure("Horizontal.TProgressbar", troughcolor="#1e293b", background="#22c55e")

        wrap = ttk.Frame(root, padding=16)
        wrap.pack(fill="both", expand=True)

        ttk.Label(wrap, text="داشبورد استخراج کارتابل فرماندار", style="Title.TLabel").pack(anchor="e")
        ttk.Label(
            wrap,
            text="مرورگر Edge جدا باز می‌شود. خودتان وارد شوید، بعد استخراج را شروع کنید.",
        ).pack(anchor="e", pady=(4, 12))

        form = ttk.Frame(wrap)
        form.pack(fill="x")
        form.columnconfigure(0, weight=1)

        ttk.Label(form, text="آدرس ورود").grid(row=0, column=1, sticky="e", padx=6)
        self.login_var = tk.StringVar(value=LOGIN_URL)
        ttk.Entry(form, textvariable=self.login_var).grid(row=0, column=0, sticky="ew", pady=4)

        ttk.Label(form, text="آدرس کارتابل").grid(row=1, column=1, sticky="e", padx=6)
        self.target_var = tk.StringVar(value=TARGET_URL)
        ttk.Entry(form, textvariable=self.target_var).grid(row=1, column=0, sticky="ew", pady=4)

        ttk.Label(form, text="فایل اکسل").grid(row=2, column=1, sticky="e", padx=6)
        default_out = os.path.join(
            os.path.dirname(os.path.abspath(__file__)),
            "kolbari_data.xlsx",
        )
        self.out_var = tk.StringVar(value=default_out)
        ttk.Entry(form, textvariable=self.out_var).grid(row=2, column=0, sticky="ew", pady=4)

        buttons = ttk.Frame(wrap)
        buttons.pack(fill="x", pady=12)
        self.open_btn = ttk.Button(buttons, text="باز کردن Edge", command=self.open_browser)
        self.open_btn.pack(side="right", padx=4)
        self.start_btn = ttk.Button(buttons, text="شروع استخراج", command=self.start_scrape)
        self.start_btn.pack(side="right", padx=4)
        self.stop_btn = ttk.Button(buttons, text="توقف", command=self.stop_scrape, state="disabled")
        self.stop_btn.pack(side="right", padx=4)
        ttk.Button(buttons, text="انتخاب فایل", command=self.pick_file).pack(side="right", padx=4)

        self.progress = ttk.Progressbar(wrap, mode="indeterminate")
        self.progress.pack(fill="x", pady=(0, 8))

        self.status_var = tk.StringVar(value="آماده")
        ttk.Label(wrap, textvariable=self.status_var).pack(anchor="e")

        self.log = tk.Text(
            wrap,
            height=18,
            bg="#020617",
            fg="#e2e8f0",
            insertbackground="#e2e8f0",
            font=("Tahoma", 10),
            relief="flat",
            wrap="word",
        )
        self.log.pack(fill="both", expand=True, pady=(8, 0))
        self.log.tag_configure("err", foreground="#f87171")
        self.log.tag_configure("ok", foreground="#4ade80")
        self.log.tag_configure("info", foreground="#93c5fd")

        self.log_line("برای شروع، دکمه باز کردن Edge را بزنید.")
        self.log_line("اگر سایت اتصال را بست، خودتان در همان مرورگر آدرس را باز کنید و وارد شوید.")
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(150, self.drain)

    def log_line(self, text, tag="info"):
        self.log.insert("end", text + "\n", tag)
        self.log.see("end")

    def set_status(self, text):
        self.status_var.set(text)

    def pick_file(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="kolbari_data.xlsx",
        )
        if path:
            self.out_var.set(path)

    def open_browser(self):
        if self.worker and self.worker.is_alive():
            return
        self.open_btn.configure(state="disabled")
        self.worker = threading.Thread(target=self._open_browser, daemon=True)
        self.worker.start()

    def _launch(self):
        os.makedirs(PROFILE_DIR, exist_ok=True)
        self.playwright = sync_playwright().start()
        last_error = None
        for channel in ("msedge", "chrome"):
            try:
                context = self.playwright.chromium.launch_persistent_context(
                    user_data_dir=PROFILE_DIR,
                    channel=channel,
                    headless=False,
                    ignore_https_errors=True,
                    locale="fa-IR",
                    viewport={"width": 1400, "height": 900},
                    args=[
                        "--disable-blink-features=AutomationControlled",
                        "--start-maximized",
                    ],
                )
                self.browser = context
                self.page = context.pages[0] if context.pages else context.new_page()
                return channel
            except Exception as exc:
                last_error = exc
        raise RuntimeError(f"Edge یا Chrome باز نشد: {last_error}")

    def _goto_soft(self, url):
        try:
            self.page.goto(url, wait_until="domcontentloaded", timeout=45000)
            return True, ""
        except Exception as exc:
            return False, str(exc)

    def _open_browser(self):
        try:
            self.events.put(("status", "در حال باز کردن Edge..."))
            channel = self._launch()
            self.events.put(("log", f"مرورگر باز شد: {channel}", "ok"))
            login = self.login_var.get().strip() or LOGIN_URL
            ok, err = self._goto_soft(login)
            if ok:
                self.events.put(("log", f"صفحه ورود باز شد: {login}", "ok"))
                self.events.put(("status", "وارد شوید، سپس استخراج را بزنید"))
            else:
                self.events.put(("log", "اتصال خودکار برقرار نشد. مرورگر باز ماند.", "err"))
                self.events.put(("log", err.splitlines()[0], "err"))
                self.events.put(("log", "خودتان در مرورگر آدرس را باز کنید و وارد شوید.", "info"))
                try:
                    self.page.goto("about:blank")
                except Exception:
                    pass
                self.events.put(("status", "خودتان آدرس را در مرورگر باز کنید"))
        except Exception as exc:
            self.events.put(("log", str(exc), "err"))
            self.events.put(("status", "خطا در باز کردن مرورگر"))
        finally:
            self.events.put(("idle",))

    def start_scrape(self):
        if not self.page:
            messagebox.showwarning("مرورگر", "اول Edge را باز کنید و وارد سامانه شوید.")
            return
        if self.worker and self.worker.is_alive():
            return
        self.stop_flag.clear()
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.progress.start(12)
        self.worker = threading.Thread(target=self._scrape, daemon=True)
        self.worker.start()

    def stop_scrape(self):
        self.stop_flag.set()
        self.log_line("درخواست توقف ثبت شد. صفحه جاری تمام می‌شود.", "info")

    def _next_available(self):
        try:
            next_btn = self.page.get_by_text("بعدی", exact=True).first
            if next_btn.count() == 0:
                return False
            classes = next_btn.get_attribute("class") or ""
            parent_classes = next_btn.locator("xpath=..").get_attribute("class") or ""
            disabled = (
                "disabled" in classes
                or "k-state-disabled" in classes
                or "disabled" in parent_classes
            )
            return not disabled and next_btn.is_visible()
        except Exception:
            return False

    def _click_next(self):
        try:
            next_btn = self.page.get_by_text("بعدی", exact=True).first
            if next_btn.count() == 0:
                return False
            next_btn.click()
            self.page.wait_for_timeout(PAGE_WAIT_MS)
            try:
                self.page.wait_for_load_state("networkidle", timeout=8000)
            except PlaywrightTimeout:
                pass
            return True
        except Exception as exc:
            self.events.put(("log", f"مشکل در رفتن به صفحه بعد: {exc}", "err"))
            return False

    def _scrape(self):
        all_records = []
        page_num = 1
        out_path = self.out_var.get().strip() or "kolbari_data.xlsx"
        try:
            current = self.page.url or ""
            if "confirmKolbari" not in current:
                target = self.target_var.get().strip() or TARGET_URL
                self.events.put(("log", f"رفتن به کارتابل: {target}", "info"))
                ok, err = self._goto_soft(target)
                if not ok:
                    self.events.put(("log", "نشد خودکار به کارتابل رفت. خودتان جدول را باز کنید و دوباره شروع را بزنید.", "err"))
                    self.events.put(("log", err.splitlines()[0], "err"))
                    return
                self.page.wait_for_timeout(2500)

            while page_num <= MAX_PAGES and not self.stop_flag.is_set():
                self.events.put(("status", f"صفحه {page_num} | رکوردها: {len(all_records)}"))
                raw_rows = self.page.evaluate(EXTRACT_JS) or []
                added = 0
                for raw in raw_rows:
                    record = map_to_columns(raw)
                    if record.get("کد ملی") or record.get("نام"):
                        all_records.append(record)
                        added += 1
                self.events.put(("log", f"صفحه {page_num}: {added} رکورد", "ok"))

                if page_num % SAVE_EVERY_N_PAGES == 0 and all_records:
                    save_to_excel(all_records, out_path)
                    self.events.put(("log", f"ذخیره میانی: {out_path}", "ok"))

                if not self._next_available():
                    self.events.put(("log", "به صفحه آخر رسیدیم.", "ok"))
                    break
                if not self._click_next():
                    self.events.put(("log", "نتوانست به صفحه بعد برود.", "err"))
                    break
                page_num += 1

            if all_records:
                save_to_excel(all_records, out_path)
                self.events.put(("log", f"تمام شد. {len(all_records)} رکورد در {page_num} صفحه.", "ok"))
                self.events.put(("log", f"فایل: {out_path}", "ok"))
                self.events.put(("status", f"تمام شد: {len(all_records)} رکورد"))
                self.events.put(("done", out_path, len(all_records)))
            else:
                self.events.put(("log", "هیچ داده‌ای استخراج نشد. اول جدول را باز کنید.", "err"))
                self.events.put(("status", "داده‌ای پیدا نشد"))
        except Exception as exc:
            self.events.put(("log", f"خطا: {exc}", "err"))
            self.events.put(("status", "خطا در استخراج"))
            if all_records:
                try:
                    save_to_excel(all_records, out_path)
                    self.events.put(("log", f"داده‌های جمع‌شده ذخیره شد: {out_path}", "ok"))
                except Exception:
                    pass
        finally:
            self.events.put(("stopped",))

    def drain(self):
        try:
            while True:
                item = self.events.get_nowait()
                kind = item[0]
                if kind == "log":
                    self.log_line(item[1], item[2] if len(item) > 2 else "info")
                elif kind == "status":
                    self.set_status(item[1])
                elif kind == "idle":
                    self.open_btn.configure(state="normal")
                elif kind == "stopped":
                    self.progress.stop()
                    self.start_btn.configure(state="normal")
                    self.stop_btn.configure(state="disabled")
                elif kind == "done":
                    messagebox.showinfo("تمام شد", f"{item[2]} رکورد ذخیره شد.\n{item[1]}")
        except queue.Empty:
            pass
        self.root.after(150, self.drain)

    def on_close(self):
        self.stop_flag.set()
        try:
            if self.browser:
                self.browser.close()
        except Exception:
            pass
        try:
            if self.playwright:
                self.playwright.stop()
        except Exception:
            pass
        self.root.destroy()


def main():
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
