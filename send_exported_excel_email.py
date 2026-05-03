#!/usr/bin/env python3
"""Email the latest exported Facebook leads workbook as an attachment."""

from __future__ import annotations

import argparse
import mimetypes
import os
import smtplib
import ssl
import sys
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

from dotenv import load_dotenv


DEFAULT_RECIPIENTS = [
    "Das.Subhojit@gmail.com",
    "sonalichak17@gmail.com",
    "arindam_cts@yahoo.com",
]

DEFAULT_SUBJECT = "Facebook Leads Export"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Send the exported Facebook leads Excel file by email.")
    parser.add_argument("--workbook", help="Excel workbook path. Defaults to the latest file in Export/.")
    parser.add_argument("--output-dir", default=None, help="Export folder. Defaults to OUTPUT_DIR from .env or Export.")
    parser.add_argument("--subject", default=DEFAULT_SUBJECT, help=f"Email subject. Default: {DEFAULT_SUBJECT!r}.")
    parser.add_argument(
        "--to",
        action="append",
        help="Recipient email address. Can be passed multiple times. Defaults to the configured team recipients.",
    )
    parser.add_argument("--send", action="store_true", help="Actually send email. Without this, only prints a dry run.")
    return parser.parse_args()


def latest_workbook(output_dir: Path) -> Path:
    candidates = [
        path
        for path in output_dir.glob("*.xlsx")
        if path.is_file() and not path.name.startswith("~$")
    ]
    if not candidates:
        raise FileNotFoundError(f"No .xlsx export files found in {output_dir}.")
    return max(candidates, key=lambda path: path.stat().st_mtime)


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


def build_text_body(workbook_path: Path) -> str:
    generated_on = datetime.now().strftime("%d-%b-%Y at %I:%M %p")
    return (
        "Hello,\n\n"
        "Please find attached the latest Facebook leads export for your review.\n\n"
        f"File attached: {workbook_path.name}\n"
        f"Sent on: {generated_on}\n\n"
        "Kindly review the leads and proceed with the required follow-up actions.\n\n"
        "Best regards,\n"
        "Subhojit Das"
    )


def build_html_body(workbook_path: Path) -> str:
    generated_on = datetime.now().strftime("%d-%b-%Y at %I:%M %p")
    return f"""\
<!doctype html>
<html>
  <body style="margin:0; padding:0; background:#f4f7fb;">
    <div style="font-family:Arial, Helvetica, sans-serif; color:#1f2937; max-width:680px; margin:0 auto; padding:28px;">
      <div style="background:#ffffff; border:1px solid #dbeafe; border-radius:8px; padding:28px;">
        <h2 style="margin:0 0 18px; color:#0b5cab; font-size:24px; line-height:1.3;">
          Facebook Leads Export
        </h2>
        <p style="font-size:17px; line-height:1.6; margin:0 0 16px;">
          Hello,
        </p>
        <p style="font-size:17px; line-height:1.6; margin:0 0 18px;">
          Please find attached the latest Facebook leads export for your review and follow-up.
        </p>
        <div style="background:#eff6ff; border-left:4px solid #0b5cab; padding:14px 16px; margin:22px 0;">
          <p style="font-size:16px; line-height:1.5; margin:0 0 8px;">
            <strong style="color:#0b5cab;">Attached file:</strong> {workbook_path.name}
          </p>
          <p style="font-size:16px; line-height:1.5; margin:0;">
            <strong style="color:#0b5cab;">Sent on:</strong> {generated_on}
          </p>
        </div>
        <p style="font-size:17px; line-height:1.6; margin:0 0 24px;">
          Kindly review the leads and proceed with the required follow-up actions.
        </p>
        <p style="font-size:17px; line-height:1.6; margin:0;">
          Best regards,<br>
          <strong style="color:#0b5cab;">Subhojit Das</strong>
        </p>
      </div>
    </div>
  </body>
</html>
"""


def add_attachment(message: EmailMessage, workbook_path: Path) -> None:
    content_type, _ = mimetypes.guess_type(workbook_path)
    if content_type:
        maintype, subtype = content_type.split("/", 1)
    else:
        maintype = "application"
        subtype = "vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    message.add_attachment(
        workbook_path.read_bytes(),
        maintype=maintype,
        subtype=subtype,
        filename=workbook_path.name,
    )


def build_message(workbook_path: Path, recipients: list[str], subject: str) -> EmailMessage:
    config = smtp_config()
    from_email = str(config["from_email"])
    from_name = str(config["from_name"])

    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = f"{from_name} <{from_email}>" if from_name else from_email
    message["To"] = ", ".join(recipients)
    message.set_content(build_text_body(workbook_path))
    message.add_alternative(build_html_body(workbook_path), subtype="html")
    add_attachment(message, workbook_path)
    return message


def send_message(message: EmailMessage) -> None:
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
        server.send_message(message)


def main() -> int:
    load_dotenv()
    args = parse_args()
    recipients = args.to or DEFAULT_RECIPIENTS

    try:
        output_dir = Path(args.output_dir or os.getenv("OUTPUT_DIR", "Export"))
        workbook_path = Path(args.workbook) if args.workbook else latest_workbook(output_dir)
        if not workbook_path.exists():
            raise FileNotFoundError(f"Workbook not found: {workbook_path}")
        message = build_message(workbook_path, recipients, args.subject)
    except (OSError, ValueError) as exc:
        print(f"Could not prepare email: {exc}", file=sys.stderr)
        return 1

    print(f"Workbook: {workbook_path}")
    print(f"Recipients: {', '.join(recipients)}")
    print(f"Subject: {args.subject}")

    if not args.send:
        print("Dry run only. Add --send to actually send the email.")
        return 0

    try:
        send_message(message)
    except (OSError, smtplib.SMTPException, ValueError) as exc:
        print(f"Email send failed: {exc}", file=sys.stderr)
        return 1

    print("Email sent successfully.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
