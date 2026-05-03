#!/usr/bin/env python3
"""Download leads from Meta Lead Center using the visible browser download button."""

from __future__ import annotations

import argparse
import csv
import os
import shutil
import sys
from pathlib import Path
from typing import cast

from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from playwright.sync_api import Error, TimeoutError, sync_playwright


DEFAULT_URL_TEMPLATE = (
    "https://business.facebook.com/latest/leads_center"
    "?asset_id={page_id}&ir_qe_exposed=1&ad_group_id={ad_group_id}"
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Use Meta Lead Center's browser download button.")
    parser.add_argument("--url", help="Full Lead Center URL. Overrides LEADS_CENTER_URL.")
    parser.add_argument("--page-id", help="Page/asset ID. Defaults to FACEBOOK_PAGE_ID.")
    parser.add_argument("--ad-group-id", help="Ad/ad-group ID. Defaults to FACEBOOK_AD_GROUP_ID.")
    parser.add_argument("--output-dir", default=None, help="Directory where downloaded files are saved.")
    parser.add_argument(
        "--profile-dir",
        default=".browser-profile",
        help="Persistent browser profile directory. Keeps your Facebook login for future runs.",
    )
    parser.add_argument(
        "--manual",
        action="store_true",
        help="Do not auto-click. Open the page and wait while you click the download button.",
    )
    parser.add_argument("--timeout-ms", type=int, default=300_000, help="Download wait timeout. Default: 5 minutes.")
    parser.add_argument(
        "--no-convert",
        action="store_true",
        help="Do not convert downloaded CSV files to .xlsx.",
    )
    return parser.parse_args()


def build_url(args: argparse.Namespace) -> str:
    load_dotenv()
    if args.url or os.getenv("LEADS_CENTER_URL"):
        return args.url or os.getenv("LEADS_CENTER_URL", "")

    page_id = args.page_id or os.getenv("FACEBOOK_PAGE_ID")
    ad_group_id = args.ad_group_id or os.getenv("FACEBOOK_AD_GROUP_ID")
    if not page_id or not ad_group_id:
        raise ValueError("Missing Lead Center URL, or FACEBOOK_PAGE_ID and FACEBOOK_AD_GROUP_ID in .env.")
    return DEFAULT_URL_TEMPLATE.format(page_id=page_id, ad_group_id=ad_group_id)


def launch_context(playwright, profile_dir: Path, output_dir: Path):
    launch_args = {
        "user_data_dir": str(profile_dir),
        "headless": False,
        "accept_downloads": True,
        "downloads_path": str(output_dir),
    }
    try:
        return playwright.chromium.launch_persistent_context(channel="chrome", **launch_args)
    except Error:
        return playwright.chromium.launch_persistent_context(**launch_args)


def click_first_visible(page, selectors: list[str], timeout_ms: int = 2_000) -> bool:
    for selector in selectors:
        locator = page.locator(selector)
        try:
            count = locator.count()
            for index in range(count):
                item = locator.nth(index)
                if item.is_visible(timeout=500) and item.is_enabled(timeout=500):
                    item.click(timeout=timeout_ms)
                    return True
        except Error:
            continue
    return False


def try_auto_click_download(page) -> bool:
    download_button_selectors = [
        '[aria-label="Download"]',
        '[aria-label*="Download" i]',
        'button:has-text("Download")',
        'div[role="button"]:has-text("Download")',
    ]
    if not click_first_visible(page, download_button_selectors):
        return False

    menu_option_selectors = [
        'div[role="menuitem"]:has-text("Download")',
        'div[role="menuitem"]:has-text("Export")',
        'div[role="menuitem"]:has-text("CSV")',
        'div[role="menuitem"]:has-text("Excel")',
        'button:has-text("Download")',
        'button:has-text("Export")',
        'button:has-text("CSV")',
        'button:has-text("Excel")',
    ]
    click_first_visible(page, menu_option_selectors, timeout_ms=3_000)
    return True


def save_download(download, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    suggested = download.suggested_filename or "facebook_leads_download"
    destination = output_dir / suggested
    if destination.exists():
        stem = destination.stem
        suffix = destination.suffix
        counter = 2
        while destination.exists():
            destination = output_dir / f"{stem}_{counter}{suffix}"
            counter += 1
    download.save_as(destination)
    return destination


def autosize_sheet(ws: Worksheet) -> None:
    for column_cells in ws.columns:
        column_index = column_cells[0].column
        if not isinstance(column_index, int):
            continue
        column_letter = get_column_letter(column_index)
        max_length = 0
        for cell in column_cells:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 45)


def csv_to_xlsx(csv_path: Path) -> Path:
    workbook = Workbook()
    ws = cast(Worksheet, workbook.active)
    ws.title = "Leads"

    with csv_path.open("r", encoding="utf-8-sig", newline="") as csv_file:
        reader = csv.reader(csv_file)
        for row in reader:
            ws.append(row)

    if ws.max_row:
        fill = PatternFill("solid", fgColor="1F4E78")
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    autosize_sheet(ws)

    xlsx_path = csv_path.with_suffix(".xlsx")
    workbook.save(xlsx_path)
    return xlsx_path


def main() -> int:
    load_dotenv()
    args = parse_args()
    try:
        url = build_url(args)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2

    output_dir = Path(args.output_dir or os.getenv("OUTPUT_DIR", "Export"))
    profile_dir = Path(args.profile_dir)
    saved_path: Path | None = None
    converted_path: Path | None = None

    with sync_playwright() as playwright:
        context = launch_context(playwright, profile_dir, output_dir)
        page = context.pages[0] if context.pages else context.new_page()
        page.goto(url, wait_until="domcontentloaded")

        print("Browser opened at Meta Lead Center.")
        print("If Facebook asks you to log in, complete login in the browser window.")
        if args.manual:
            print("Manual mode: click the download button in the browser. Waiting for the downloaded file...")
        else:
            print("Trying to click the download button automatically. If it stalls, rerun with --manual.")

        try:
            with page.expect_download(timeout=args.timeout_ms) as download_info:
                if not args.manual:
                    clicked = try_auto_click_download(page)
                    if not clicked:
                        print("Could not auto-find the download button. Please click it manually now.")
                else:
                    page.bring_to_front()
            saved_path = save_download(download_info.value, output_dir)
            if not args.no_convert and saved_path.suffix.lower() == ".csv":
                converted_path = csv_to_xlsx(saved_path)
        except TimeoutError:
            print("No download was detected before timeout.", file=sys.stderr)
            print("Tip: rerun with --manual, then click the download icon and any export/CSV option.", file=sys.stderr)
            context.close()
            return 1
        finally:
            try:
                context.close()
            except Error:
                pass

    if shutil.which("file"):
        pass
    if saved_path is None:
        print("No download path was captured.", file=sys.stderr)
        return 1
    print(f"Downloaded Lead Center export to {saved_path}")
    if converted_path:
        print(f"Converted CSV export to {converted_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
