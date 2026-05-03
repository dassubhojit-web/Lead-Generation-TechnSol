#!/usr/bin/env python3
"""Send an email to addresses from the latest Facebook leads Excel export."""

from __future__ import annotations

import argparse
import os
import smtplib
import ssl
import sys
from email.message import EmailMessage
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from openpyxl import load_workbook


DEFAULT_BODY = "Hello, This is test email"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Email leads from an Excel file.")
    parser.add_argument("--workbook", help="Excel workbook path. Defaults to the latest Export/Facebook_Leads_*.xlsx.")
    parser.add_argument("--sheet", default="Leads", help="Worksheet name. Default: Leads.")
    parser.add_argument("--subject", default="Test email", help="Email subject. Default: Test email.")
    parser.add_argument("--body", default=DEFAULT_BODY, help=f"Email body. Default: {DEFAULT_BODY!r}.")
    parser.add_argument("--send", action="store_true", help="Actually send email. Without this, only prints a dry run.")
    parser.add_argument("--limit", type=int, help="Limit number of recipients for testing.")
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


def read_recipients(workbook_path: Path, sheet_name: str, limit: int | None = None) -> list[dict[str, str]]:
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
    email_index = header_map.get("email")
    name_index = header_map.get("full_name")

    if email_index is None:
        raise ValueError("EMAIL column not found.")
    if name_index is None:
        raise ValueError("FULL_NAME column not found.")

    recipients: list[dict[str, str]] = []
    seen: set[str] = set()
    for row in rows:
        email = str(row[email_index] or "").strip()
        full_name = str(row[name_index] or "").strip()
        if not email or "@" not in email:
            continue
        email_key = email.casefold()
        if email_key in seen:
            continue
        seen.add(email_key)
        recipients.append({"email": email, "full_name": full_name})
        if limit and len(recipients) >= limit:
            break

    return recipients


def smtp_config() -> dict[str, str | int | bool]:
    load_dotenv()
    host = os.getenv("SMTP_HOST")
    username = os.getenv("SMTP_USERNAME")
    password = os.getenv("SMTP_PASSWORD")
    from_email = os.getenv("SMTP_FROM_EMAIL") or username

    if not host or not username or not password or not from_email:
        raise ValueError(
            "Missing SMTP config in .env. Required: SMTP_HOST, SMTP_PORT, "
            "SMTP_USERNAME, SMTP_PASSWORD, SMTP_FROM_EMAIL."
        )

    port = int(os.getenv("SMTP_PORT", "587"))
    use_ssl = os.getenv("SMTP_USE_SSL", "").strip().lower() in {"1", "true", "yes"}
    return {
        "host": host,
        "port": port,
        "username": username,
        "password": password,
        "from_email": from_email,
        "from_name": os.getenv("SMTP_FROM_NAME", ""),
        "use_ssl": use_ssl,
    }


def build_message(from_email: str, from_name: str, recipient: dict[str, str], subject: str, body: str) -> EmailMessage:
    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = f"{from_name} <{from_email}>" if from_name else from_email
    message["To"] = recipient["email"]
    message.set_content(body)
    return message


def send_messages(recipients: list[dict[str, str]], subject: str, body: str) -> None:
    config = smtp_config()
    context = ssl.create_default_context()

    if config["use_ssl"]:
        server = smtplib.SMTP_SSL(str(config["host"]), int(config["port"]), context=context)
    else:
        server = smtplib.SMTP(str(config["host"]), int(config["port"]))

    with server:
        if not config["use_ssl"]:
            server.starttls(context=context)
        server.login(str(config["username"]), str(config["password"]))
        for recipient in recipients:
            message = build_message(
                str(config["from_email"]),
                str(config["from_name"]),
                recipient,
                subject,
                body,
            )
            server.send_message(message)
            print(f"Sent: {recipient['email']} ({recipient['full_name']})")


def main() -> int:
    args = parse_args()

    try:
        workbook_path = Path(args.workbook) if args.workbook else latest_export()
        recipients = read_recipients(workbook_path, args.sheet, args.limit)
    except (OSError, ValueError) as exc:
        print(f"Could not read recipients: {exc}", file=sys.stderr)
        return 1

    print(f"Workbook: {workbook_path}")
    print(f"Recipients found: {len(recipients)}")

    if not recipients:
        return 0

    if not args.send:
        print("Dry run only. Add --send to actually send emails.")
        for recipient in recipients:
            print(f"Would send: {recipient['email']} ({recipient['full_name']})")
        return 0

    try:
        send_messages(recipients, args.subject, args.body)
    except (OSError, smtplib.SMTPException, ValueError) as exc:
        print(f"Email send failed: {exc}", file=sys.stderr)
        return 1

    print(f"Sent {len(recipients)} email(s).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
