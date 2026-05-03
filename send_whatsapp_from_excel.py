#!/usr/bin/env python3
"""Send WhatsApp messages to PHONE values from the latest Facebook leads Excel export."""

from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path
from typing import Any

import requests
from dotenv import load_dotenv
from openpyxl import load_workbook


DEFAULT_BODY = "Hello, This is test email"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Send WhatsApp messages from Excel lead phone numbers.")
    parser.add_argument("--workbook", help="Excel workbook path. Defaults to the latest Export/Facebook_Leads_*.xlsx.")
    parser.add_argument("--sheet", default="Leads", help="Worksheet name. Default: Leads.")
    parser.add_argument("--body", default=DEFAULT_BODY, help=f"Text body. Default: {DEFAULT_BODY!r}.")
    parser.add_argument(
        "--country-code",
        default=os.getenv("DEFAULT_PHONE_COUNTRY_CODE", "1"),
        help="Country code for local numbers without one. Default: 1.",
    )
    parser.add_argument("--limit", type=int, help="Limit number of recipients for testing.")
    parser.add_argument("--send", action="store_true", help="Actually send WhatsApp messages. Dry run by default.")
    parser.add_argument(
        "--template-name",
        help="Optional approved WhatsApp template name. Use this for business-initiated messages outside the 24h window.",
    )
    parser.add_argument("--template-language", default="en_US", help="Template language code. Default: en_US.")
    return parser.parse_args()


def latest_export() -> Path:
    load_dotenv()
    output_dir = Path(os.getenv("OUTPUT_DIR", "Export"))
    candidates = [
        path
        for path in output_dir.glob("*.xlsx")
        if not path.name.startswith("~$")
    ]
    if not candidates:
        raise FileNotFoundError(f"No .xlsx export files found in {output_dir}.")
    return max(candidates, key=lambda path: path.stat().st_mtime)


def normalize_header(value: Any) -> str:
    return str(value or "").strip().casefold()


def normalize_phone(value: Any, country_code: str) -> str:
    raw = str(value or "").strip()
    if not raw:
        return ""
    digits = re.sub(r"\D", "", raw)
    if not digits:
        return ""

    country_code = re.sub(r"\D", "", country_code)
    if len(digits) == 10 and country_code:
        return country_code + digits
    if digits.startswith("00"):
        return digits[2:]
    return digits


def mask_phone(phone: str) -> str:
    if len(phone) <= 4:
        return "*" * len(phone)
    return "*" * max(len(phone) - 4, 0) + phone[-4:]


def read_recipients(workbook_path: Path, sheet_name: str, country_code: str, limit: int | None) -> list[dict[str, str]]:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    if sheet_name not in workbook.sheetnames:
        available = ", ".join(workbook.sheetnames)
        raise ValueError(f"Sheet {sheet_name!r} not found. Available sheets: {available}")

    ws = workbook[sheet_name]
    rows = ws.iter_rows(values_only=True)
    try:
        headers = next(rows)
    except StopIteration:
        return []

    header_map = {normalize_header(header): index for index, header in enumerate(headers)}
    phone_index = header_map.get("phone")
    name_index = header_map.get("full_name")

    if phone_index is None:
        raise ValueError("PHONE column not found.")
    if name_index is None:
        raise ValueError("FULL_NAME column not found.")

    recipients: list[dict[str, str]] = []
    seen: set[str] = set()
    for row in rows:
        phone = normalize_phone(row[phone_index], country_code)
        full_name = str(row[name_index] or "").strip()
        if not phone or len(phone) < 8:
            continue
        if phone in seen:
            continue
        seen.add(phone)
        recipients.append({"phone": phone, "full_name": full_name})
        if limit and len(recipients) >= limit:
            break
    return recipients


def whatsapp_config() -> dict[str, str]:
    load_dotenv()
    token = os.getenv("WHATSAPP_ACCESS_TOKEN") or os.getenv("FACEBOOK_ACCESS_TOKEN")
    phone_number_id = os.getenv("WHATSAPP_PHONE_NUMBER_ID")
    graph_version = os.getenv("WHATSAPP_GRAPH_API_VERSION") or os.getenv("GRAPH_API_VERSION", "v23.0")

    if not token or not phone_number_id:
        raise ValueError(
            "Missing WhatsApp config in .env. Required: WHATSAPP_PHONE_NUMBER_ID and "
            "WHATSAPP_ACCESS_TOKEN. If WHATSAPP_ACCESS_TOKEN is omitted, FACEBOOK_ACCESS_TOKEN is used."
        )

    return {
        "token": token,
        "phone_number_id": phone_number_id,
        "graph_version": graph_version,
    }


def build_payload(recipient: dict[str, str], body: str, template_name: str | None, template_language: str) -> dict[str, Any]:
    if template_name:
        return {
            "messaging_product": "whatsapp",
            "to": recipient["phone"],
            "type": "template",
            "template": {
                "name": template_name,
                "language": {"code": template_language},
            },
        }

    return {
        "messaging_product": "whatsapp",
        "recipient_type": "individual",
        "to": recipient["phone"],
        "type": "text",
        "text": {
            "preview_url": False,
            "body": body,
        },
    }


def send_whatsapp_message(config: dict[str, str], payload: dict[str, Any]) -> dict[str, Any]:
    url = (
        f"https://graph.facebook.com/{config['graph_version']}/"
        f"{config['phone_number_id']}/messages"
    )
    response = requests.post(
        url,
        headers={
            "Authorization": f"Bearer {config['token']}",
            "Content-Type": "application/json",
        },
        json=payload,
        timeout=30,
    )
    data = response.json()
    if response.status_code >= 400 or "error" in data:
        error = data.get("error", data)
        message = error.get("message", error) if isinstance(error, dict) else error
        code = error.get("code") if isinstance(error, dict) else None
        raise RuntimeError(f"{message}" + (f" (code {code})" if code else ""))
    return data


def main() -> int:
    args = parse_args()

    try:
        workbook_path = Path(args.workbook) if args.workbook else latest_export()
        recipients = read_recipients(workbook_path, args.sheet, args.country_code, args.limit)
    except (OSError, ValueError) as exc:
        print(f"Could not read recipients: {exc}", file=sys.stderr)
        return 1

    print(f"Workbook: {workbook_path}")
    print(f"Recipients found: {len(recipients)}")

    if not recipients:
        return 0

    if not args.send:
        print("Dry run only. Add --send to actually send WhatsApp messages.")
        for recipient in recipients:
            print(f"Would send: {mask_phone(recipient['phone'])} ({recipient['full_name']})")
        return 0

    try:
        config = whatsapp_config()
    except ValueError as exc:
        print(f"WhatsApp send failed: {exc}", file=sys.stderr)
        return 1

    sent = 0
    failed = 0
    for recipient in recipients:
        payload = build_payload(recipient, args.body, args.template_name, args.template_language)
        try:
            result = send_whatsapp_message(config, payload)
            message_id = ((result.get("messages") or [{}])[0]).get("id", "")
            sent += 1
            print(f"Sent: {mask_phone(recipient['phone'])} ({recipient['full_name']}) {message_id}")
        except (requests.RequestException, RuntimeError, ValueError) as exc:
            failed += 1
            print(f"Failed: {mask_phone(recipient['phone'])} ({recipient['full_name']}): {exc}", file=sys.stderr)

    print(f"WhatsApp send complete. Sent={sent} Failed={failed}")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
