#!/usr/bin/env python3
"""Convert CAP New Prospect Intake .msg emails into an Excel open-house list.

Example:
    python cap_email_to_open_house.py \
        --emails ./emails \
        --template "CAP Open House list 20206.xlsx" \
        --output "CAP Open House imported.xlsx"

Dependencies:
    pip install extract-msg beautifulsoup4 openpyxl
"""

from __future__ import annotations

import argparse
import re
import shutil
from copy import copy
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable

import extract_msg
from bs4 import BeautifulSoup
from openpyxl import load_workbook

HEADERS = [
    "Number ", "First Name", "Last Name", "Age", "Parent Email",
    "Phone Number", "Cadet Email", "Notes", "Date of Registration"
]

FIELD_ALIASES = {
    "Form Completed By": "completed_by",
    "Date": "date",
    "Cadet Last Name": "last_name",
    "Cadet First Name": "first_name",
    "Cadet Email": "cadet_email",
    "Cadet Phone": "cadet_phone",
    "Grade in School": "grade",
    "Address": "address",
    "City": "city",
    "State": "state",
    "Zip Code": "zip_code",
    "Why do you want to join?": "why_join",
    "Referred by a Thunderbolt member?": "referred",
    "Referrer’s Name": "referrer",
    "Referrer's Name": "referrer",
    "Parent/Guardian Full Name": "parent_name",
    "Parent/Guardian Email": "parent_email",
    "Parent/Guardian Phone": "parent_phone",
    "Relationship to Cadet": "relationship",
    "Submitter": "submitter",
}


def clean(value: object) -> str:
    text = "" if value is None else str(value)
    text = text.replace("\xa0", " ").replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", text).strip()


def normalize_label(label: str) -> str:
    return clean(label).rstrip(":").strip()


def extract_fields(msg_path: Path) -> Dict[str, str]:
    """Read one Outlook .msg file and return normalized intake fields."""
    msg = extract_msg.Message(str(msg_path))
    html = msg.htmlBody
    body = msg.body or ""
    fields: Dict[str, str] = {}

    if html:
        if isinstance(html, bytes):
            html = html.decode("utf-8", errors="replace")
        soup = BeautifulSoup(html, "html.parser")
        for row in soup.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if len(cells) < 2:
                continue
            label = normalize_label(cells[0].get_text(" ", strip=True))
            value = clean(cells[1].get_text(" ", strip=True))
            key = FIELD_ALIASES.get(label)
            if key:
                fields[key] = value

    # Fallback for emails whose table is available only as plain text.
    if not fields and body:
        labels = sorted(FIELD_ALIASES, key=len, reverse=True)
        pattern = re.compile(
            r"(?im)^\s*(" + "|".join(re.escape(x) for x in labels) + r")\s*:?\s*(.*?)\s*$"
        )
        for match in pattern.finditer(body):
            key = FIELD_ALIASES[normalize_label(match.group(1))]
            fields[key] = clean(match.group(2))

    if not fields:
        raise ValueError("No intake-form fields were found")
    return fields


def parse_date(value: str):
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, fmt).date()
        except (TypeError, ValueError):
            pass
    return value or None


def copy_row_format(ws, source_row: int, target_row: int, max_col: int = 9) -> None:
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for col in range(1, max_col + 1):
        src = ws.cell(source_row, col)
        dst = ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        dst.alignment = copy(src.alignment)
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.protection = copy(src.protection)


def choose_source_sheet(wb, requested: str | None):
    if requested:
        if requested not in wb.sheetnames:
            raise ValueError(f"Sheet {requested!r} was not found. Available: {', '.join(wb.sheetnames)}")
        return wb[requested]
    for ws in wb.worksheets:
        values = [ws.cell(1, c).value for c in range(1, 10)]
        if values[:9] == HEADERS:
            return ws
    raise ValueError("Could not find a sheet with the expected nine-column header row")


def make_output_sheet(wb, source_ws, sheet_name: str):
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name, 0)
    ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
    ws.freeze_panes = source_ws.freeze_panes
    for col_letter, dim in source_ws.column_dimensions.items():
        ws.column_dimensions[col_letter].width = dim.width
        ws.column_dimensions[col_letter].hidden = dim.hidden
    for col in range(1, 10):
        src = source_ws.cell(1, col)
        dst = ws.cell(1, col, src.value)
        if src.has_style:
            dst._style = copy(src._style)
        dst.alignment = copy(src.alignment)
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
    ws.row_dimensions[1].height = source_ws.row_dimensions[1].height
    return ws


def build_notes(fields: Dict[str, str], include_details: bool) -> str | None:
    if not include_details:
        return None
    parts = []
    if fields.get("completed_by"):
        parts.append(f"Completed by: {fields['completed_by']}")
    if fields.get("parent_name"):
        relationship = f" ({fields['relationship']})" if fields.get("relationship") else ""
        parts.append(f"Parent/Guardian: {fields['parent_name']}{relationship}")
    address = ", ".join(x for x in [fields.get("address"), fields.get("city"), fields.get("state"), fields.get("zip_code")] if x)
    if address:
        parts.append(f"Address: {address}")
    if fields.get("referred"):
        referral = fields["referred"]
        if fields.get("referrer") and fields["referrer"].lower() not in {"none", "n/a", "na"}:
            referral += f" - {fields['referrer']}"
        parts.append(f"Referred: {referral}")
    if fields.get("why_join"):
        parts.append(f"Why joining: {fields['why_join']}")
    return " | ".join(parts) or None


def iter_msg_files(folder: Path, recursive: bool) -> Iterable[Path]:
    pattern = "**/*.msg" if recursive else "*.msg"
    return sorted(folder.glob(pattern), key=lambda p: p.name.lower())


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--emails", type=Path, required=True, help="Folder containing .msg files")
    parser.add_argument("--template", type=Path, required=True, help="CAP Open House .xlsx template")
    parser.add_argument("--output", type=Path, required=True, help="Output .xlsx filename")
    parser.add_argument("--source-sheet", help="Template sheet to copy. Auto-detected if omitted")
    parser.add_argument("--sheet-name", default="Imported Requests", help="Name of the generated worksheet")
    parser.add_argument("--recursive", action="store_true", help="Also read .msg files in subfolders")
    parser.add_argument("--include-details-in-notes", action="store_true", help="Put extra form details in Notes")
    args = parser.parse_args()

    if not args.emails.is_dir():
        parser.error(f"Email folder not found: {args.emails}")
    if not args.template.is_file():
        parser.error(f"Template not found: {args.template}")

    messages = list(iter_msg_files(args.emails, args.recursive))
    if not messages:
        parser.error(f"No .msg files found in: {args.emails}")

    args.output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(args.template, args.output)
    wb = load_workbook(args.output)
    source_ws = choose_source_sheet(wb, args.source_sheet)
    ws = make_output_sheet(wb, source_ws, args.sheet_name)

    errors = []
    output_row = 2
    format_row = 2 if source_ws.max_row >= 2 else 1

    for number, msg_path in enumerate(messages, start=1):
        try:
            fields = extract_fields(msg_path)
            row = [
                number,
                fields.get("first_name"),
                fields.get("last_name"),
                fields.get("grade"),
                fields.get("parent_email") or fields.get("cadet_email"),
                fields.get("parent_phone") or fields.get("cadet_phone"),
                fields.get("cadet_email"),
                build_notes(fields, args.include_details_in_notes),
                parse_date(fields.get("date", "")),
            ]
            copy_row_format(ws, format_row, output_row)
            for col, value in enumerate(row, start=1):
                ws.cell(output_row, col, value)
            ws.cell(output_row, 9).number_format = "m/d/yyyy"
            output_row += 1
        except Exception as exc:
            errors.append(f"{msg_path.name}: {exc}")

    if output_row == 2:
        raise RuntimeError("No messages could be imported:\n" + "\n".join(errors))

    ws.auto_filter.ref = f"A1:I{output_row - 1}"
    wb.save(args.output)

    print(f"Created {args.output} with {output_row - 2} row(s).")
    if errors:
        print(f"Skipped {len(errors)} file(s):")
        for error in errors:
            print(f"  - {error}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
