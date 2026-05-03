#!/usr/bin/env python3
"""Export Facebook leads, then email the newly exported workbook."""

from __future__ import annotations

import argparse
import re
import subprocess
import sys
from pathlib import Path


EXPORT_SCRIPT = Path("export_facebook_leads.py")
EMAIL_SCRIPT = Path("send_exported_excel_email.py")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Export Facebook leads and email the exported Excel workbook.")
    parser.add_argument("--dry-run-email", action="store_true", help="Export leads but preview the email without sending.")
    return parser.parse_args()


def run_command(command: list[str]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(command, text=True, capture_output=True, check=False)


def extract_export_path(output: str) -> Path:
    match = re.search(r"\bto\s+(.+?\.xlsx)\s*$", output.strip(), re.MULTILINE)
    if not match:
        raise ValueError(f"Could not find exported workbook path in output:\n{output}")
    return Path(match.group(1))


def main() -> int:
    args = parse_args()
    python = sys.executable

    print("Step 1/2: Exporting Facebook leads...")
    export_result = run_command([python, str(EXPORT_SCRIPT)])
    if export_result.stdout:
        print(export_result.stdout.strip())
    if export_result.stderr:
        print(export_result.stderr.strip(), file=sys.stderr)
    if export_result.returncode != 0:
        return export_result.returncode

    try:
        workbook_path = extract_export_path(export_result.stdout)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    if not workbook_path.exists():
        print(f"Exported workbook was not found: {workbook_path}", file=sys.stderr)
        return 1

    print("Step 2/2: Sending exported workbook by email...")
    email_command = [python, str(EMAIL_SCRIPT), "--workbook", str(workbook_path)]
    if not args.dry_run_email:
        email_command.append("--send")

    email_result = run_command(email_command)
    if email_result.stdout:
        print(email_result.stdout.strip())
    if email_result.stderr:
        print(email_result.stderr.strip(), file=sys.stderr)

    return email_result.returncode


if __name__ == "__main__":
    raise SystemExit(main())
