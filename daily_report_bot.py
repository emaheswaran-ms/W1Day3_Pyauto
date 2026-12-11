import ctypes
import os
import re
import time
from datetime import datetime
from pathlib import Path

import pyautogui
import win32clipboard
import win32gui
from openpyxl import Workbook
from openpyxl.styles import Font


URL = "https://www.goodreturns.in/gold-rates/"
PAGE_LOAD_SECONDS = 15
EXCEL_WAIT_SECONDS = 30
PURITIES = ("24K", "22K", "18K")


def open_chrome_and_copy_page():
    # Open Goodreturns in Chrome from the Windows Run dialog.
    pyautogui.hotkey("win", "r")
    time.sleep(1)
    pyautogui.write(f"chrome {URL}", interval=0.03)
    pyautogui.press("enter")
    time.sleep(PAGE_LOAD_SECONDS)

    # Copy the webpage and check that the clipboard received new content.
    clipboard_before = ctypes.windll.user32.GetClipboardSequenceNumber()
    pyautogui.hotkey("ctrl", "home")
    pyautogui.hotkey("ctrl", "a")
    pyautogui.hotkey("ctrl", "c")
    time.sleep(1)

    if ctypes.windll.user32.GetClipboardSequenceNumber() == clipboard_before:
        raise SystemExit(
            "Chrome did not copy new content. Check that the webpage has focus."
        )

    win32clipboard.OpenClipboard()
    try:
        if not win32clipboard.IsClipboardFormatAvailable(
            win32clipboard.CF_UNICODETEXT
        ):
            raise SystemExit("Chrome did not copy any page text.")

        return win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()


def get_gold_rates(page_text):
    # Normalize spaces, tabs, line breaks, and the minus sign.
    text = " ".join(page_text.replace("−", "-").split())

    # Find the India table and its 1-gram row.
    section = re.search(
        r"Today Gold Price Per Gram in India\s*\(INR\)"
        r"\s+Gram\s+24K\s+22K\s+18K\s+1(?=\s|₹)\s*",
        text,
        flags=re.IGNORECASE,
    )

    if section is None:
        raise SystemExit(
            "The copied text did not contain the India 1-gram rate table. "
            "Check that Goodreturns loaded and the webpage has focus."
        )

    # Read each price and daily change, for example ₹13,118 (+16).
    cell_pattern = (
        r"₹\s*([\d,]+(?:\.\d+)?)"
        r"\s*\(\s*([+-]?\s*[\d,]+(?:\.\d+)?)\s*\)"
    )
    row_text = text[section.end():]
    row = re.match(r"\s*".join([cell_pattern] * len(PURITIES)), row_text)

    if row is None:
        raise SystemExit(
            f"Found the 1-gram row but could not read all three rates: {row_text[:150]}"
        )

    prices = {}
    changes = {}

    for index, purity in enumerate(PURITIES):
        price, change = row.group(2 * index + 1, 2 * index + 2)
        prices[purity] = float(price.replace(",", ""))
        changes[purity] = float(change.replace(",", "").replace(" ", ""))

    return prices, changes


def save_excel_report(prices, changes):
    daily_changes = [changes[purity] for purity in PURITIES]

    if all(change < 0 for change in daily_changes):
        comment = "Buy Gold"
    elif all(change > 0 for change in daily_changes):
        comment = "Don't Buy"
    elif all(change == 0 for change in daily_changes):
        comment = "No Change"
    else:
        comment = "Mixed Movement"

    report_time = datetime.now()
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Gold Rates"

    # Row 1 contains the report date and time.
    sheet.append(["Report date and time", report_time])
    sheet["B1"].number_format = "dd/mm/yyyy hh:mm:ss"

    # Row 2 contains the gold prices per gram.
    sheet.append([
        "Price (₹/gram)",
        prices["24K"], "24K",
        prices["22K"], "22K",
        prices["18K"], "18K",
    ])

    # Row 3 contains the daily changes per gram.
    sheet.append([
        "Daily change (₹/gram)",
        changes["24K"], "24K",
        changes["22K"], "22K",
        changes["18K"], "18K",
    ])

    # Row 4 contains one bold comment for all three purities.
    sheet.append(["Comment", comment])
    sheet["A4"].font = Font(bold=True)
    sheet["B4"].font = Font(bold=True)

    for column in ("B", "D", "F"):
        sheet[f"{column}2"].number_format = "#,##0.00"
        sheet[f"{column}3"].number_format = "+#,##0.00;-#,##0.00;0.00"

    sheet.column_dimensions["A"].width = 26
    sheet.column_dimensions["B"].width = 24

    report_name = f"Daily_report_{report_time:%d-%m-%Y}.xlsx"
    report_path = Path(__file__).resolve().with_name(report_name)

    try:
        workbook.save(report_path)
    except PermissionError:
        raise SystemExit(f"Close {report_name} in Excel and run the script again.")

    print(f"Excel report saved to {report_path}")
    return report_path


def open_excel_and_save_screenshot(report_path):
    screenshot_path = report_path.with_suffix(".png")
    report_title = report_path.stem.casefold()

    try:
        os.startfile(str(report_path))
    except OSError as error:
        raise SystemExit(f"The report was saved, but it could not be opened: {error}")

    print("Waiting for the report to appear in Excel...")
    deadline = time.monotonic() + EXCEL_WAIT_SECONDS

    while time.monotonic() < deadline:
        window = win32gui.GetForegroundWindow()

        if (
            window
            and win32gui.GetClassName(window) == "XLMAIN"
            and report_title in win32gui.GetWindowText(window).casefold()
        ):
            win32gui.ShowWindow(window, 3)  # Maximize the Excel window.
            time.sleep(8)  # Allow Excel to draw the worksheet.

            if win32gui.GetForegroundWindow() == window:
                pyautogui.screenshot().save(str(screenshot_path))
                print(f"Screenshot saved to {screenshot_path}")
                return

        time.sleep(0.25)

    raise SystemExit(
        "The workbook was saved, but the report did not appear in the foreground. "
        "Click the Excel workbook within 30 seconds when running the script."
    )


if __name__ == "__main__":
    page_text = open_chrome_and_copy_page()
    prices, changes = get_gold_rates(page_text)
    report_path = save_excel_report(prices, changes)
    open_excel_and_save_screenshot(report_path)