#!/usr/bin/env python3
"""Export Meta/Facebook Lead Ads leads to an Excel workbook."""

from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, cast
from urllib.parse import parse_qs, urlparse

import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet


BASE_FIELDS = [
    "lead_id",
    "created_time",
    "form_id",
    "form_name",
    "form_status",
    "ad_id",
    "ad_name",
    "adset_id",
    "adset_name",
    "campaign_id",
    "campaign_name",
    "is_organic",
    "platform",
]

LEAD_FIELDS = ",".join(
    [
        "id",
        "created_time",
        "ad_id",
        "ad_name",
        "adset_id",
        "adset_name",
        "campaign_id",
        "campaign_name",
        "form_id",
        "is_organic",
        "platform",
        "field_data",
    ]
)

LEAD_CENTER_UI_WORDS = {
    "add custom stage",
    "ad id",
    "audiences",
    "bulk edit",
    "campaign",
    "complete form",
    "conversion rate",
    "converted",
    "converted leads",
    "forms",
    "intake",
    "intake leads",
    "paid",
    "pipeline view",
    "qualified",
    "select dates",
    "source",
    "status",
    "table view",
}


class MetaApiError(RuntimeError):
    """Raised when Meta returns an API error."""


def read_token_from_user_file(path: Path) -> str | None:
    if not path.exists():
        return None
    text = path.read_text(encoding="utf-8").strip()
    if not text:
        return None

    candidates: list[str] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        lowered = line.lower()
        if "password" in lowered or "email" in lowered or "username" in lowered:
            continue
        if "=" in line:
            key, value = line.split("=", 1)
            if "token" in key.lower():
                candidates.append(value.strip().strip("'\""))
        elif ":" in line:
            key, value = line.split(":", 1)
            if "token" in key.lower():
                candidates.append(value.strip().strip("'\""))
        else:
            candidates.append(line.strip().strip("'\""))

    for token in candidates:
        if is_plausible_meta_token(token):
            return token
    return None


def is_plausible_meta_token(token: str) -> bool:
    if not token or len(token) < 80:
        return False
    if "@" in token or any(char.isspace() for char in token):
        return False
    return token.startswith(("EA", "EAA", "EAAB", "EAAG"))


def graph_get(url: str, params: dict[str, Any], timeout: int = 30) -> dict[str, Any]:
    response = requests.get(url, params=params, timeout=timeout)
    try:
        payload = response.json()
    except ValueError as exc:
        raise MetaApiError(f"Meta returned a non-JSON response: HTTP {response.status_code}") from exc

    if response.status_code >= 400 or "error" in payload:
        error = payload.get("error", {})
        message = error.get("message") or payload
        code = error.get("code")
        error_subcode = error.get("error_subcode")
        details = build_meta_error_message(str(message), code, error_subcode)
        details += f"\nEndpoint: {url.split('?')[0]}"
        if "access_token" not in params:
            details += "\nNote: this request used a Meta paging URL returned by the API."
        raise MetaApiError(details)
    return payload


def build_meta_error_message(message: str, code: Any, error_subcode: Any) -> str:
    details = f"Meta API error: {message}"
    if code:
        details += f" (code {code}"
        if error_subcode:
            details += f", subcode {error_subcode}"
        details += ")"

    lowered = message.lower()
    if "pages_manage_ads" in lowered:
        details += (
            "\n\nFix: generate a new token that includes pages_manage_ads, then make sure the app/user has "
            "access to Page 1354466437970378 in Meta Business Settings. Without this, Meta will not let "
            "the script list the Page's lead forms."
        )
    if "leads_retrieval" in lowered:
        details += (
            "\n\nFix: generate a new token that includes leads_retrieval and assign Leads Access for this "
            "Page in Meta Business Settings."
        )
    if "unsupported get request" in lowered or "object does not exist" in lowered:
        details += (
            "\n\nFix: verify the Page/Form ID belongs to the business assets available to this token."
        )
    if "error validating access token" in lowered or "invalid oauth" in lowered:
        details += "\n\nFix: the token is invalid or expired. Generate a fresh token and update .env."
    return details


def paginate(url: str, params: dict[str, Any]) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    next_url: str | None = url
    next_params: dict[str, Any] | None = params

    while next_url:
        payload = graph_get(next_url, next_params or {})
        records.extend(payload.get("data", []))
        next_url = payload.get("paging", {}).get("next")
        next_params = None

    return records


def get_forms(base_url: str, page_id: str, token: str) -> list[dict[str, Any]]:
    url = f"{base_url}/{page_id}/leadgen_forms"
    params = {
        "access_token": token,
        "limit": 100,
        "fields": "id,name,status,leads_count,created_time",
    }
    return paginate(url, params)


def get_page_access_token(base_url: str, page_id: str, user_token: str) -> str | None:
    url = f"{base_url}/me/accounts"
    params = {
        "access_token": user_token,
        "fields": "id,name,access_token",
        "limit": 100,
    }
    for page in paginate(url, params):
        if str(page.get("id")) == str(page_id):
            return page.get("access_token")
    return None


def get_form_details(base_url: str, form_id: str, token: str) -> dict[str, Any]:
    url = f"{base_url}/{form_id}"
    params = {
        "access_token": token,
        "fields": "id,name,status,leads_count,created_time",
    }
    return graph_get(url, params)


def get_leads(base_url: str, form_id: str, token: str) -> list[dict[str, Any]]:
    url = f"{base_url}/{form_id}/leads"
    params = {
        "access_token": token,
        "limit": 100,
        "fields": LEAD_FIELDS,
    }
    return paginate(url, params)


def get_lead(base_url: str, lead_id: str, token: str) -> dict[str, Any]:
    url = f"{base_url}/{lead_id}"
    params = {
        "access_token": token,
        "fields": LEAD_FIELDS,
    }
    return graph_get(url, params)


def flatten_lead(lead: dict[str, Any], form: dict[str, Any]) -> dict[str, Any]:
    row: dict[str, Any] = {
        "lead_id": lead.get("id"),
        "created_time": lead.get("created_time"),
        "form_id": lead.get("form_id") or form.get("id"),
        "form_name": form.get("name"),
        "form_status": form.get("status"),
        "ad_id": lead.get("ad_id"),
        "ad_name": lead.get("ad_name"),
        "adset_id": lead.get("adset_id"),
        "adset_name": lead.get("adset_name"),
        "campaign_id": lead.get("campaign_id"),
        "campaign_name": lead.get("campaign_name"),
        "is_organic": lead.get("is_organic"),
        "platform": lead.get("platform"),
    }

    for field in lead.get("field_data", []) or []:
        name = field.get("name")
        values = field.get("values", [])
        if name:
            row[name] = "; ".join(str(value) for value in values)

    return row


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


def style_header(ws: Worksheet) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_workbook(rows: list[dict[str, Any]], forms: list[dict[str, Any]], output_path: Path) -> None:
    workbook = Workbook()
    leads_ws = cast(Worksheet, workbook.active)
    leads_ws.title = "Leads"

    dynamic_fields = sorted({key for row in rows for key in row if key not in BASE_FIELDS})
    headers = BASE_FIELDS + dynamic_fields
    leads_ws.append(headers)
    for row in rows:
        leads_ws.append([row.get(header) for header in headers])
    style_header(leads_ws)
    autosize_sheet(leads_ws)

    forms_ws = workbook.create_sheet("Forms")
    forms_headers = ["id", "name", "status", "leads_count", "created_time", "exported_leads"]
    forms_ws.append(forms_headers)
    exported_by_form: dict[str, int] = {}
    for row in rows:
        form_id = str(row.get("form_id") or "")
        exported_by_form[form_id] = exported_by_form.get(form_id, 0) + 1
    for form in forms:
        form_id = str(form.get("id") or "")
        forms_ws.append(
            [
                form.get("id"),
                form.get("name"),
                form.get("status"),
                form.get("leads_count"),
                form.get("created_time"),
                exported_by_form.get(form_id, 0),
            ]
        )
    style_header(forms_ws)
    autosize_sheet(forms_ws)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def read_manual_leads(input_path: Path, default_stage: str = "Intake") -> list[dict[str, Any]]:
    if not input_path.exists():
        raise FileNotFoundError(f"Manual input file does not exist: {input_path}")

    if input_path.suffix.lower() == ".csv":
        with input_path.open("r", encoding="utf-8-sig", newline="") as csv_file:
            reader = csv.DictReader(csv_file)
            rows = []
            for index, source_row in enumerate(reader, 1):
                row = {normalize_header(key): value for key, value in source_row.items() if key}
                row.setdefault("lead_id", f"manual-{index}")
                row.setdefault("stage", default_stage)
                row.setdefault("source", "Facebook Lead Center manual export")
                rows.append(row)
            return rows

    text = input_path.read_text(encoding="utf-8")
    rows = extract_lead_center_text_rows(text, default_stage)
    if rows:
        return rows

    rows = []
    for index, line in enumerate(text.splitlines(), 1):
        name = line.strip()
        if not name:
            continue
        rows.append(
            {
                "lead_id": f"manual-{index}",
                "lead_name": name,
                "stage": default_stage,
                "source": "Facebook Lead Center manual copy",
            }
        )
    return rows


def extract_lead_center_text_rows(text: str, default_stage: str) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    seen: set[str] = set()

    for line in text.splitlines():
        candidate = clean_visible_lead_line(line)
        if not candidate or not is_likely_lead_name(candidate):
            continue
        key = candidate.casefold()
        if key in seen:
            continue
        seen.add(key)
        rows.append(
            {
                "lead_id": f"visible-{len(rows) + 1}",
                "lead_name": candidate,
                "stage": default_stage,
                "status": "Complete form",
                "source": "Facebook Lead Center visible text",
            }
        )

    return rows


def clean_visible_lead_line(line: str) -> str:
    cleaned = line.strip()
    cleaned = cleaned.replace("\u2026", "...")
    cleaned = re.sub(r"\s+", " ", cleaned)
    cleaned = re.sub(r"\.{2,}.*$", "", cleaned).strip()
    cleaned = re.sub(r"\s+(Paid|Complete form)\b.*$", "", cleaned, flags=re.IGNORECASE).strip()
    return cleaned


def is_likely_lead_name(value: str) -> bool:
    lowered = value.casefold()
    if lowered in LEAD_CENTER_UI_WORDS:
        return False
    if any(word in lowered for word in ("lead", "view", "campaign", "select", "custom", "conversion")):
        return False
    if any(char.isdigit() for char in value):
        return False
    words = value.split()
    if len(words) < 2 or len(words) > 5:
        return False
    return all(re.fullmatch(r"[A-Za-z][A-Za-z.'-]*", word) for word in words)


def normalize_header(header: str) -> str:
    cleaned = header.strip().lower().replace(" ", "_")
    return "".join(char for char in cleaned if char.isalnum() or char == "_") or "field"


def write_manual_workbook(rows: list[dict[str, Any]], output_path: Path) -> None:
    workbook = Workbook()
    ws = cast(Worksheet, workbook.active)
    ws.title = "Intake Leads"

    preferred_headers = [
        "lead_id",
        "lead_name",
        "name",
        "first_name",
        "last_name",
        "email",
        "phone",
        "stage",
        "status",
        "source",
        "created_time",
        "notes",
    ]
    headers = [header for header in preferred_headers if any(header in row for row in rows)]
    headers.extend(sorted({key for row in rows for key in row if key not in headers}))
    if not headers:
        headers = ["lead_id", "lead_name", "stage", "source"]

    ws.append(headers)
    for row in rows:
        ws.append([row.get(header) for header in headers])
    style_header(ws)
    autosize_sheet(ws)

    summary_ws = workbook.create_sheet("Summary")
    summary_ws.append(["Metric", "Value"])
    summary_ws.append(["Total intake leads", len(rows)])
    summary_ws.append(["Source", "Manual Lead Center export/copy"])
    summary_ws.append(["Generated at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    style_header(summary_ws)
    autosize_sheet(summary_ws)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Export Meta/Facebook Lead Ads leads to Excel.")
    parser.add_argument("--page-id", help="Facebook Page ID. Overrides FACEBOOK_PAGE_ID.")
    parser.add_argument(
        "--leads-center-url",
        help="Full Lead Center URL. The script extracts asset_id and ad_group_id.",
    )
    parser.add_argument(
        "--form-id",
        action="append",
        dest="form_ids",
        help="Lead form ID to export. Can be passed more than once.",
    )
    parser.add_argument("--ad-id", help="Keep only leads from this ad ID. Overrides FACEBOOK_AD_ID.")
    parser.add_argument("--adset-id", help="Keep only leads from this ad set ID. Overrides FACEBOOK_ADSET_ID.")
    parser.add_argument(
        "--ad-group-id",
        help="Keep leads where ad_id or adset_id matches this value. Overrides FACEBOOK_AD_GROUP_ID.",
    )
    parser.add_argument("--campaign-id", help="Keep only leads from this campaign ID. Overrides FACEBOOK_CAMPAIGN_ID.")
    parser.add_argument("--lead-id", help="Fetch one known Lead ID directly. Overrides FACEBOOK_LEAD_ID.")
    parser.add_argument(
        "--manual-input",
        help="CSV or text file exported/copied from Lead Center. Use this when Meta API permissions are unavailable.",
    )
    parser.add_argument("--manual-stage", default="Intake", help="Stage name for manual text imports. Default: Intake.")
    parser.add_argument("--output", help="Excel output path. Defaults to Export/Facebook_Leads_<DD-Mon-YYYY_HHMMSS>.xlsx.")
    parser.add_argument("--token-file", default="User-id.txt", help="Fallback file containing only the access token.")
    return parser.parse_args()


def lead_matches_filters(row: dict[str, Any], filters: dict[str, str | None]) -> bool:
    ad_id = filters.get("ad_id")
    adset_id = filters.get("adset_id")
    ad_group_id = filters.get("ad_group_id")
    campaign_id = filters.get("campaign_id")

    if ad_id and str(row.get("ad_id") or "") != ad_id:
        return False
    if adset_id and str(row.get("adset_id") or "") != adset_id:
        return False
    if campaign_id and str(row.get("campaign_id") or "") != campaign_id:
        return False
    if ad_group_id:
        row_ad_id = str(row.get("ad_id") or "")
        row_adset_id = str(row.get("adset_id") or "")
        if ad_group_id not in {row_ad_id, row_adset_id}:
            return False
    return True


def parse_leads_center_url(url: str | None) -> tuple[str | None, str | None]:
    if not url:
        return None, None
    parsed = urlparse(url if "://" in url else f"https://business.facebook.com/latest/{url.lstrip('/')}")
    query = parse_qs(parsed.query)
    page_id = first_query_value(query, "asset_id")
    ad_group_id = first_query_value(query, "ad_group_id")
    return page_id, ad_group_id


def first_query_value(query: dict[str, list[str]], key: str) -> str | None:
    values = query.get(key) or []
    return values[0] if values else None


def export_filename(prefix: str, now: datetime | None = None) -> str:
    generated_at = now or datetime.now()
    return f"{prefix}_{generated_at.strftime('%d-%b-%Y_%H%M%S')}.xlsx"


def main() -> int:
    load_dotenv()
    args = parse_args()

    if args.manual_input:
        output_path = Path(args.output) if args.output else Path(os.getenv("OUTPUT_DIR", "Export")) / export_filename("Intake_Leads")
        try:
            rows = read_manual_leads(Path(args.manual_input), args.manual_stage)
            write_manual_workbook(rows, output_path)
        except (OSError, ValueError) as exc:
            print(f"Manual export failed: {exc}", file=sys.stderr)
            return 1
        print(f"Exported {len(rows)} manual intake lead(s) to {output_path}")
        return 0

    token = os.getenv("FACEBOOK_ACCESS_TOKEN") or read_token_from_user_file(Path(args.token_file))
    if not token:
        print(
            "Missing access token. Add FACEBOOK_ACCESS_TOKEN to .env, or put only the token in User-id.txt.",
            file=sys.stderr,
        )
        return 2

    version = os.getenv("GRAPH_API_VERSION", "v23.0").strip()
    base_url = f"https://graph.facebook.com/{version}"

    env_form_ids = [
        form_id.strip()
        for form_id in os.getenv("FACEBOOK_FORM_IDS", "").split(",")
        if form_id.strip()
    ]
    form_ids = args.form_ids or env_form_ids
    lead_id = args.lead_id or os.getenv("FACEBOOK_LEAD_ID")
    url_page_id, url_ad_group_id = parse_leads_center_url(args.leads_center_url or os.getenv("LEADS_CENTER_URL"))
    page_id = args.page_id or os.getenv("FACEBOOK_PAGE_ID") or os.getenv("FACEBOOK_ASSET_ID") or url_page_id
    filters = {
        "ad_id": args.ad_id or os.getenv("FACEBOOK_AD_ID"),
        "adset_id": args.adset_id or os.getenv("FACEBOOK_ADSET_ID"),
        "ad_group_id": args.ad_group_id or os.getenv("FACEBOOK_AD_GROUP_ID") or url_ad_group_id,
        "campaign_id": args.campaign_id or os.getenv("FACEBOOK_CAMPAIGN_ID"),
    }

    try:
        if lead_id:
            lead = get_lead(base_url, lead_id, token)
            rows = [flatten_lead(lead, {"id": lead.get("form_id"), "name": "Direct lead lookup"})]
            forms = [{"id": lead.get("form_id"), "name": "Direct lead lookup"}]
            if args.output:
                output_path = Path(args.output)
            else:
                output_dir = Path(os.getenv("OUTPUT_DIR", "Export"))
                output_path = output_dir / export_filename(f"Facebook_Lead_{lead_id}")
            write_workbook(rows, forms, output_path)
            print(f"Exported 1 lead to {output_path}")
            return 0

        if page_id and not form_ids:
            page_token = get_page_access_token(base_url, page_id, token)
            if page_token:
                token = page_token
            else:
                print(
                    f"Could not find Page {page_id} in /me/accounts. Confirm this token has Page access.",
                    file=sys.stderr,
                )
                return 1

        if form_ids:
            forms = [get_form_details(base_url, form_id, token) for form_id in form_ids]
        elif page_id:
            forms = get_forms(base_url, page_id, token)
        else:
            print("Missing FACEBOOK_PAGE_ID or FACEBOOK_FORM_IDS. Add one to .env or pass CLI args.", file=sys.stderr)
            return 2

        rows: list[dict[str, Any]] = []
        for form in forms:
            form_id = str(form.get("id"))
            if not form_id:
                continue
            for lead in get_leads(base_url, form_id, token):
                row = flatten_lead(lead, form)
                if lead_matches_filters(row, filters):
                    rows.append(row)

        rows.sort(key=lambda row: str(row.get("created_time") or ""), reverse=True)

        if args.output:
            output_path = Path(args.output)
        else:
            output_dir = Path(os.getenv("OUTPUT_DIR", "Export"))
            output_path = output_dir / export_filename("Facebook_Leads")

        write_workbook(rows, forms, output_path)
    except MetaApiError as exc:
        print(str(exc), file=sys.stderr)
        return 1
    except requests.RequestException as exc:
        print(f"Network error while calling Meta API: {exc}", file=sys.stderr)
        return 1

    print(f"Exported {len(rows)} leads from {len(forms)} form(s) to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
