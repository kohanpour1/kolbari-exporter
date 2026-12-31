#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ربات استخراج اطلاعات کارتابل فرمانداری
سامانه مبادلات مرزی (marz.tpo.ir)
"""

import sys
import os
import datetime
from typing import List, Dict

if (
    getattr(sys, "abiflags", "") == "t"
    or sys.executable.lower().endswith("t.exe")
    or "free-threading" in sys.version.lower()
):
    print("")
    print("This is free-threaded Python 3.13t. Playwright cannot run on it.")
    print("Install regular Python 3.12 from https://www.python.org/downloads/")
    print("Do NOT check free-threaded. DO check Add python.exe to PATH.")
    print("Then run install.bat and run.bat again.")
    print("")
    raise SystemExit(1)

from openpyxl import Workbook
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
from rich.console import Console
from rich.panel import Panel
from rich.progress import Progress, SpinnerColumn, BarColumn, TextColumn, TimeElapsedColumn
from rich.table import Table
from rich import box
from rich.prompt import Confirm

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    os.system("chcp 65001 >nul")

console = Console(force_terminal=True)

LOGIN_URL = "https://marz.taarco.ir/default"
TARGET_URL = "https://marz.tpo.ir/confirmKolbari"
OUTPUT_PREFIX = "kolbari_data"
PAGE_WAIT_MS = 2500
MAX_PAGES = 1000
SAVE_EVERY_N_PAGES = 10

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


def show_welcome():
    welcome_text = """
[bold cyan]ربات استخراج اطلاعات کارتابل فرمانداری[/bold cyan]

این ابزار اطلاعات جدول را از تمام صفحات استخراج کرده
و در فایل اکسل ذخیره می‌کند.

[yellow]مراحل کار:[/yellow]
1. مرورگر Edge باز می‌شود
2. خودتان وارد سامانه شوید
3. به این پنجره برگردید و Enter بزنید
"""
    console.print(
        Panel(
            welcome_text,
            title="[bold green]سامانه مبادلات مرزی[/bold green]",
            border_style="bright_blue",
            padding=(1, 2),
        )
    )


def launch_browser(playwright):
    try:
        browser = playwright.chromium.launch(channel="msedge", headless=False, slow_mo=50)
        return browser, "Microsoft Edge"
    except Exception as edge_error:
        try:
            browser = playwright.chromium.launch(channel="chrome", headless=False, slow_mo=50)
            return browser, "Google Chrome"
        except Exception as chrome_error:
            raise RuntimeError(
                "Microsoft Edge پیدا نشد. Edge را نصب کنید و دوباره run.bat را بزنید.\n"
                f"Edge: {edge_error}\nChrome: {chrome_error}"
            )


def extract_rows_from_page(page):
    try:
        rows_data = page.evaluate(
            """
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
        )
        return rows_data or []
    except Exception as e:
        console.print(f"[red]خطا در استخراج صفحه: {e}[/red]")
        return []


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


def is_next_available(page) -> bool:
    try:
        next_btn = page.get_by_text("بعدی", exact=True).first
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


def click_next(page) -> bool:
    try:
        next_btn = page.get_by_text("بعدی", exact=True).first
        if next_btn.count() == 0:
            return False
        next_btn.click()
        page.wait_for_timeout(PAGE_WAIT_MS)
        try:
            page.wait_for_load_state("networkidle", timeout=8000)
        except PlaywrightTimeout:
            pass
        return True
    except Exception as e:
        console.print(f"[yellow]مشکل در رفتن به صفحه بعد: {e}[/yellow]")
        return False


def save_to_excel(all_data, final: bool = False) -> str:
    if not all_data:
        return ""
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    suffix = "" if final else f"_partial_{timestamp}"
    filename = f"{OUTPUT_PREFIX}{suffix}.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "kolbari"
    ws.append(COLUMNS)
    for rec in all_data:
        ws.append([rec.get(col, "") for col in COLUMNS])
    wb.save(filename)
    return filename


def main():
    show_welcome()
    if not Confirm.ask("[bold]آیا آماده‌اید که شروع کنیم؟[/bold]", default=True):
        console.print("[yellow]عملیات لغو شد.[/yellow]")
        return

    all_records = []
    page_num = 1

    with sync_playwright() as p:
        console.print("\n[cyan]در حال باز کردن Microsoft Edge...[/cyan]")
        browser, browser_name = launch_browser(p)
        console.print(f"[green]مرورگر: {browser_name}[/green]")
        context = browser.new_context(viewport={"width": 1400, "height": 900}, locale="fa-IR")
        page = context.new_page()

        try:
            console.print(f"[green]رفتن به صفحه ورود:[/green] {LOGIN_URL}")
            page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
            console.print(
                Panel(
                    "[bold yellow]لطفاً در مرورگر وارد سامانه شوید.[/bold yellow]\n"
                    "پس از ورود موفق، به این پنجره برگردید و [bold]Enter[/bold] را بزنید.",
                    title="ورود به سامانه",
                    border_style="yellow",
                )
            )
            input()

            if "confirmKolbari" not in page.url:
                console.print("[cyan]رفتن به صفحه کارتابل...[/cyan]")
                page.goto(TARGET_URL, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_timeout(3000)

            console.print("[bold green]شروع استخراج داده‌ها...[/bold green]\n")

            with Progress(
                SpinnerColumn(),
                TextColumn("[progress.description]{task.description}"),
                BarColumn(),
                TextColumn("[progress.percentage]{task.percentage:>3.0f}%"),
                TimeElapsedColumn(),
                console=console,
                transient=False,
            ) as progress:
                task = progress.add_task("[cyan]در حال استخراج صفحات...", total=None)

                while page_num <= MAX_PAGES:
                    progress.update(
                        task,
                        description=f"[cyan]صفحه {page_num} | رکوردها: {len(all_records)}",
                    )
                    raw_rows = extract_rows_from_page(page)
                    page_records = 0
                    for raw in raw_rows:
                        record = map_to_columns(raw)
                        if record.get("کد ملی") or record.get("نام"):
                            all_records.append(record)
                            page_records += 1
                    console.print(f"  [dim]صفحه {page_num}: {page_records} رکورد[/dim]")

                    if page_num % SAVE_EVERY_N_PAGES == 0 and all_records:
                        partial = save_to_excel(all_records, final=False)
                        console.print(f"  [green]ذخیره میانی: {partial}[/green]")

                    if not is_next_available(page):
                        console.print("\n[bold green]به صفحه آخر رسیدیم.[/bold green]")
                        break
                    if not click_next(page):
                        console.print("[yellow]نتوانست به صفحه بعد برود. توقف.[/yellow]")
                        break
                    page_num += 1
                    progress.advance(task)

                progress.update(task, completed=True, description="[green]استخراج تمام شد")
        except Exception as e:
            console.print(f"\n[bold red]خطای غیرمنتظره: {e}[/bold red]")
            import traceback

            traceback.print_exc()
        finally:
            browser.close()

    if all_records:
        final_file = save_to_excel(all_records, final=True)
        console.print(
            Panel(
                f"[bold green]تمام شد[/bold green]\n\n"
                f"تعداد رکوردها: [bold]{len(all_records)}[/bold]\n"
                f"صفحات: [bold]{page_num}[/bold]\n"
                f"فایل: [bold cyan]{final_file}[/bold cyan]",
                title="گزارش نهایی",
                border_style="green",
            )
        )
        sample = all_records[:5]
        table = Table(title="نمونه ۵ رکورد اول", box=box.ROUNDED)
        for col in COLUMNS[:6]:
            table.add_column(col, style="cyan")
        for rec in sample:
            table.add_row(*[str(rec.get(c, ""))[:20] for c in COLUMNS[:6]])
        console.print(table)
    else:
        console.print("[bold red]هیچ داده‌ای استخراج نشد.[/bold red]")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        console.print("\n[yellow]توسط کاربر متوقف شد.[/yellow]")
    except Exception as e:
        console.print(f"[bold red]خطا: {e}[/bold red]")
