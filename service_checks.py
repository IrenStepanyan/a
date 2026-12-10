"""
Reads the "Ծառայողական ստուգումներ" Excel file (one sheet per department) and
returns the checks of the chosen period, ready to be put into report.docx / report.pdf.

Sheet columns:  Name | Created Date | Completed Date | Assignment No. | (Outcome - optional)

Settings come from conf.txt (all optional except SERVICE_CHECKS_PATH):

    SERVICE_CHECKS_PATH=T:/Security/Ծառայողական ստուգումներ.xlsx
    YEAR=2026
    SERVICE_MODE=month            (month | range | year)  - default: month
    SERVICE_START=2               (first month, only for range)
    SERVICE_END=4                 (last month, only for range)
    SERVICE_DATE_FIELD=created    (created | completed)   - default: created

In "month" mode the month is taken from MONTH in conf.txt, so the service checks
always match the rest of the report.
"""

from __future__ import annotations

import calendar
import re
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

MONTHS_EN = ["january", "february", "march", "april", "may", "june", "july",
             "august", "september", "october", "november", "december"]

# Typos / alternative names accepted for the sheets (compared without case and spaces).
SHEET_ALIASES = {
    "Internal Security": ["Internal Security", "Internal Securiy"],
    "Economic Security": ["Economic Security", "Economic Securiy"],
    "Information Security": ["Information Security", "Infomration Security",
                             "Infomration Securiy", "Information Securiy"],
}

# Header names accepted for each column (letters and digits only, lower case).
COLUMN_ALIASES = {
    "name":       {"name", "title", "checkname"},
    "created":    {"createddate", "created", "datecreated", "createdon"},
    "completed":  {"completeddate", "completed", "datecompleted", "completedon"},
    "assignment": {"assignmentno", "assignmentnumber", "assignment", "no"},
    "outcome":    {"outcome", "decision", "result"},
}
REQUIRED_COLUMNS = ("created", "completed")

NOT_COMPLETED_TEXT = "не завершено"


# ----------------------------------------------------------------------
# Period
# ----------------------------------------------------------------------

def _month_number(value: str, setting: str) -> int:
    """Accept 8, '8', 'August' or 'august'."""
    text = value.strip().lower()
    if text.isdigit():
        number = int(text)
    elif text in MONTHS_EN:
        number = MONTHS_EN.index(text) + 1
    else:
        raise ValueError(f"{setting}: '{value}' is not a month (use 1-12 or an English month name)")
    if not 1 <= number <= 12:
        raise ValueError(f"{setting}: month must be 1-12, got {number}")
    return number


def build_period(raw: Dict[str, str], month_name: str) -> Tuple[date, date, str]:
    """Return (first_day, last_day, description) from the conf.txt values."""
    mode = raw.get("SERVICE_MODE", "month").strip().lower()
    year_text = raw.get("YEAR", "").strip()
    if year_text:
        year = int(year_text)
    else:
        year = date.today().year
        print(f"NOTE: YEAR is not set in conf.txt, using {year} for the service checks.")

    if mode == "month":
        month = _month_number(month_name, "MONTH")
        last = calendar.monthrange(year, month)[1]
        return date(year, month, 1), date(year, month, last), f"{month:02d}.{year}"

    if mode == "range":
        start = _month_number(raw.get("SERVICE_START", ""), "SERVICE_START")
        end = _month_number(raw.get("SERVICE_END", ""), "SERVICE_END")
        if start > end:
            raise ValueError(f"SERVICE_START ({start}) is after SERVICE_END ({end})")
        last = calendar.monthrange(year, end)[1]
        return date(year, start, 1), date(year, end, last), f"{start:02d}-{end:02d}.{year}"

    if mode == "year":
        return date(year, 1, 1), date(year, 12, 31), str(year)

    raise ValueError(f"SERVICE_MODE must be month, range or year, got '{mode}'")


# ----------------------------------------------------------------------
# Reading Excel
# ----------------------------------------------------------------------

def _norm(value: object) -> str:
    return re.sub(r"[^0-9a-zA-Z\u0400-\u04FF\u0530-\u058F]", "", str(value or "")).lower()


def _to_date(value: object, where: str, warnings: List[str]) -> Optional[date]:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        try:
            return from_excel(value).date()
        except Exception:
            warnings.append(f"{where}: cannot read date number {value!r}")
            return None

    text = str(value).strip()
    if text in ("", "-", "—", "–"):
        return None

    match = re.match(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{4})", text)
    if match:
        try:
            return date(int(match.group(3)), int(match.group(2)), int(match.group(1)))
        except ValueError:
            pass
    match = re.match(r"^(\d{4})[./-](\d{1,2})[./-](\d{1,2})", text)
    if match:
        try:
            return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            pass

    warnings.append(f"{where}: cannot read date {text!r}")
    return None


def _find_sheet(workbook, sheet_name: str):
    wanted = {_norm(name) for name in SHEET_ALIASES.get(sheet_name, [sheet_name])}
    wanted.add(_norm(sheet_name))
    for ws in workbook.worksheets:
        if _norm(ws.title) in wanted:
            return ws
    return None


def _read_sheet(ws, warnings: List[str]) -> List[Dict[str, object]]:
    header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return []

    columns: Dict[str, int] = {}
    for index, header in enumerate(header_row):
        key = _norm(header)
        for field, aliases in COLUMN_ALIASES.items():
            if key in aliases and field not in columns:
                columns[field] = index

    missing = [f for f in REQUIRED_COLUMNS if f not in columns]
    if missing:
        found = [str(h) for h in header_row if h is not None]
        raise ValueError(f"Sheet '{ws.title}': column(s) not found: {', '.join(missing)}. "
                         f"Headers in the sheet: {found}")

    def cell(row: tuple, field: str) -> object:
        index = columns.get(field)
        return row[index] if index is not None and index < len(row) else None

    rows = []
    for excel_row, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not any(v is not None and str(v).strip() != "" for v in row):
            continue
        where = f"{ws.title} row {excel_row}"
        outcome = cell(row, "outcome")
        rows.append({
            "created": _to_date(cell(row, "created"), where + " (Created Date)", warnings),
            "completed": _to_date(cell(row, "completed"), where + " (Completed Date)", warnings),
            "description": "" if outcome is None else str(outcome).strip(),
            "assignment": "" if cell(row, "assignment") is None else str(cell(row, "assignment")).strip(),
        })
    return rows


def _fmt(value: Optional[date]) -> str:
    return value.strftime("%d/%m/%Y") if value else ""


# ----------------------------------------------------------------------
# Public API
# ----------------------------------------------------------------------

def load_incidents(raw: Dict[str, str], month_name: str,
                   sheet_by_source: Dict[str, str]) -> Optional[Dict[str, List[Dict[str, str]]]]:
    """
    Returns {report_file_name: [ {"dates": "01/12/2026 - 03/12/2026", "description": "..."} ]}
    for every report file listed in sheet_by_source ({"Report.xlsx": "Internal Security", ...}),
    or None when SERVICE_CHECKS_PATH is not set in conf.txt (feature switched off).
    """
    path_text = raw.get("SERVICE_CHECKS_PATH", "").strip()
    if not path_text:
        print("SERVICE_CHECKS_PATH is not set - final tables are left empty.")
        return None

    excel_path = Path(path_text.replace("\\", "/"))
    if not excel_path.exists():
        parent = excel_path.parent
        if parent.exists():
            hint = f"\nFiles actually in {parent}: " + ", ".join(p.name for p in parent.glob("*.xls*"))
        else:
            hint = f"\nFolder not reachable: {parent}"
        raise FileNotFoundError(f"Service checks file not found: {excel_path}{hint}")

    field = raw.get("SERVICE_DATE_FIELD", "created").strip().lower()
    if field not in ("created", "completed"):
        raise ValueError(f"SERVICE_DATE_FIELD must be created or completed, got '{field}'")

    start, end, period_text = build_period(raw, month_name)
    print(f"\nService checks: {excel_path}")
    print(f"Period: {start} - {end} (by {field} date)")

    warnings: List[str] = []
    workbook = load_workbook(excel_path, data_only=True)
    result: Dict[str, List[Dict[str, str]]] = {}

    for source, sheet_name in sheet_by_source.items():
        ws = _find_sheet(workbook, sheet_name)
        if ws is None:
            raise ValueError(f"Sheet '{sheet_name}' not found in {excel_path.name}. "
                             f"Sheets in the file: {', '.join(workbook.sheetnames)}")

        selected = []
        skipped = 0
        for row in _read_sheet(ws, warnings):
            key_date = row[field]
            if key_date is None:
                if field == "created":
                    skipped += 1
                continue
            if start <= key_date <= end:
                selected.append(row)
        if skipped:
            warnings.append(f"{sheet_name}: {skipped} row(s) without a readable Created Date were skipped")

        selected.sort(key=lambda r: (r[field], r["assignment"]))
        result[source] = [
            {
                "dates": f"{_fmt(r['created'])} - {_fmt(r['completed']) or NOT_COMPLETED_TEXT}",
                "description": r["description"],
            }
            for r in selected
        ]
        print(f"  {sheet_name}: {len(selected)} check(s)")

    for warning in warnings:
        print("WARNING:", warning)
    return result
