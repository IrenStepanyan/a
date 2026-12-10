"""
Reads the "Ծառայողական ստուգումներ" Excel file (one sheet per department) and returns the
checks of the report period, ready for the final tables in report.docx / report.pdf.

Sheet columns:  Name | Created Date | Completed Date | Assignment No. | (Outcome - optional)

Settings in conf.txt:
    SERVICE_CHECKS_PATH=T:/Security/Ծառայողական ստուգումներ.xlsx
    SERVICE_DATE_FIELD=created        (created | completed)  - default: created
The period itself (month / range / year / custom dates) is set in conf.txt, see period.py.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import load_workbook

from excel_utils import compact, find_header_row, find_sheet, parse_cell_date
from period import Period

# Sheet names accepted for each department (typos included).
SHEET_ALIASES = {
    "Internal Security": ["Internal Security", "Internal Securiy"],
    "Economic Security": ["Economic Security", "Economic Securiy"],
    "Information Security": ["Information Security", "Infomration Security",
                             "Infomration Securiy", "Information Securiy"],
}

COLUMN_ALIASES = {
    "created":    {compact(x) for x in ("Created Date", "Created", "Date Created")},
    "completed":  {compact(x) for x in ("Completed Date", "Completed", "Date Completed")},
    "assignment": {compact(x) for x in ("Assignment No.", "Assignment Number", "Assignment")},
    "outcome":    {compact(x) for x in ("Outcome", "Decision", "Result")},
}

NOT_COMPLETED_TEXT = "не завершено"


def _fmt(value: Optional[date]) -> str:
    return value.strftime("%d/%m/%Y") if value else ""


def _read_sheet(ws, warnings: List[str]) -> List[Dict[str, object]]:
    header_row, columns = find_header_row(ws, COLUMN_ALIASES, ["created", "completed"])

    def cell(row: tuple, field: str) -> object:
        index = columns.get(field)
        return row[index] if index is not None and index < len(row) else None

    def read_date(row: tuple, field: str, excel_row: int, label: str) -> Optional[date]:
        value = cell(row, field)
        parsed = parse_cell_date(value)
        if parsed is None and value is not None and str(value).strip() not in ("", "-"):
            warnings.append(f"{ws.title} row {excel_row} ({label}): cannot read date {value!r}")
        return parsed

    rows = []
    for excel_row, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True),
                                    start=header_row + 1):
        if not any(v is not None and str(v).strip() != "" for v in row):
            continue
        outcome = cell(row, "outcome")
        assignment = cell(row, "assignment")
        rows.append({
            "created": read_date(row, "created", excel_row, "Created Date"),
            "completed": read_date(row, "completed", excel_row, "Completed Date"),
            "description": "" if outcome is None else str(outcome).strip(),
            "assignment": "" if assignment is None else str(assignment).strip(),
        })
    return rows


def load_incidents(raw: Dict[str, str], period: Period,
                   sheet_by_source: Dict[str, str]) -> Optional[Dict[str, List[Dict[str, str]]]]:
    """
    Returns {report_file_name: [{"dates": "01/12/2026 - 03/12/2026", "description": "..."}]}
    for every report file in sheet_by_source ({"Report.xlsx": "Internal Security", ...}),
    or None when SERVICE_CHECKS_PATH is not set (feature switched off).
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

    print(f"\nService checks: {excel_path}")
    print(f"Period: {period.describe()} (by {field} date)")

    warnings: List[str] = []
    workbook = load_workbook(excel_path, data_only=True)
    result: Dict[str, List[Dict[str, str]]] = {}

    for source, sheet_name in sheet_by_source.items():
        ws = find_sheet(workbook, SHEET_ALIASES.get(sheet_name, [sheet_name]))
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
            if period.contains(key_date):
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
