from __future__ import annotations

from collections import OrderedDict
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Union

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from period import MONTHS_EN, MONTHS_RU, load_period
from service_checks import load_incidents


CONFIG_FILE = Path("conf.txt")
OUTPUT_DIR = Path("output")
WORD_OUTPUT_FILE = OUTPUT_DIR / "report.docx"
PDF_OUTPUT_FILE = OUTPUT_DIR / "report.pdf"
INCLUDE_SUMMARY_TABLES = True

REPORT_TITLE = ""
SHEET_NAME = ""
FILE_TITLES: Dict[str, str] = {}
EXCEL_FILES: List[Path] = []

# Report file -> sheet name in the "Ծառայողական ստուգումներ" workbook.
# Only these two blocks get incidents in their final table.
SERVICE_CHECK_SHEETS: Dict[str, str] = {
    "Report.xlsx": "Internal Security",
    "Result_rep.xlsx": "Information Security",
}
# Filled in main(): {report file name: [{"dates": ..., "description": ...}, ...]}
SERVICE_INCIDENTS: Dict[str, List[Dict[str, str]]] = {}

# Edit these values by hand when the first cell in the final 3x2 table
# should be different for a specific Excel file.
SUMMARY_ROW_NAMES: Dict[str, str] = {
    "Report2.xlsx": "",
    "Report1.xlsx": "",
    "Result_rep.xlsx": "",
}


def normalize_path(path: str) -> Path:
    """Normalize config paths while keeping Windows-style paths readable."""
    return Path(path.strip().replace("\\", "/"))


def normalize_sheet_name(name: str) -> str:
    """Convert the configured month to the sheet format: first char upper, rest lower."""
    name = name.strip()
    if not name:
        return ""
    return name[0].upper() + name[1:].lower()


def read_config(filename: Union[Path, str] = CONFIG_FILE) -> Dict[str, object]:
    """Read report title, month sheet, Excel paths, and department titles from conf.txt."""
    config_path = Path(filename)
    raw_config: Dict[str, str] = {}

    with config_path.open("r", encoding="utf-8") as file:
        for line in file:
            line = line.strip()
            if not line or "=" not in line:
                continue

            key, value = line.split("=", 1)
            raw_config[key.strip()] = value.strip()

    title = raw_config.get("FILE_NAME", "Report")
    sheet_name = normalize_sheet_name(raw_config.get("MONTH", ""))
    if not sheet_name:
        raise ValueError("MONTH is missing in conf.txt")

    files: List[Path] = []
    file_titles: Dict[str, str] = {}

    index = 1
    while True:
        path_key = f"FILE{index}_PATH"
        title_key = f"FILE{index}_TITLE"

        if path_key not in raw_config:
            break

        file_path = normalize_path(raw_config[path_key])
        files.append(file_path)
        file_titles[file_path.name] = raw_config.get(title_key, file_path.name)
        index += 1

    return {
        "report_title": title,
        "sheet_name": sheet_name,
        "excel_files": files,
        "file_titles": file_titles,
        "raw": raw_config,
    }


def find_excel_files() -> List[Path]:
    """Return only the exact Excel files listed in conf.txt."""
    excel_files: List[Path] = []
    seen_paths = set()

    for file_path in EXCEL_FILES:
        path_key = str(file_path.resolve() if file_path.exists() else file_path).lower()

        if path_key in seen_paths:
            print("Duplicate Excel path skipped:", file_path)
            continue

        if not file_path.exists():
            raise FileNotFoundError(f"Configured Excel file not found: {file_path}")

        seen_paths.add(path_key)
        excel_files.append(file_path)

    print("Excel files found:", len(excel_files))
    for file_path in excel_files:
        print(" -", file_path)

    return excel_files


def normalize_cell(value: object) -> str:
    """Return a stable value for comparing pasted table copies."""
    if value is None:
        return ""
    return str(value).replace("\xa0", " ").strip()


def meaningful_cell(value: object) -> bool:
    text = normalize_cell(value)
    return text not in {"", "-", "—", "–"}


def table_signature(headers: List[object], rows: List[List[object]]) -> tuple:
    return (
        tuple(normalize_cell(value) for value in headers),
        tuple(tuple(normalize_cell(value) for value in row) for row in rows),
    )


def has_meaningful_table_data(headers: List[object], rows: List[List[object]]) -> bool:
    values = list(headers)
    for row in rows:
        values.extend(row)
    return sum(1 for value in values if meaningful_cell(value)) >= 2


def visible_row_values(sheet, row_index: int) -> tuple:
    """Return values from visible cells only, skipping hidden rows and columns."""
    if sheet.row_dimensions[row_index].hidden:
        return tuple()

    values = []
    for column_index in range(1, sheet.max_column + 1):
        column_letter = get_column_letter(column_index)
        if sheet.column_dimensions[column_letter].hidden:
            values.append(None)
            continue

        values.append(sheet.cell(row_index, column_index).value)

    return tuple(values)


def is_nonempty_row(row: Iterable[object]) -> bool:
    return any(cell is not None and str(cell).strip() != "" for cell in row)


def select_sheet(workbook, file_name: str):
    """Use the only visible sheet, or the configured month sheet when there are many."""
    visible_sheets = [sheet for sheet in workbook.worksheets if sheet.sheet_state == "visible"]

    if len(visible_sheets) == 1:
        return visible_sheets[0]

    if SHEET_NAME not in workbook.sheetnames:
        available_sheets = ", ".join(sheet.title for sheet in visible_sheets)
        raise ValueError(
            f"Sheet '{SHEET_NAME}' not found in {file_name}. Available visible sheets: {available_sheets}"
        )

    sheet = workbook[SHEET_NAME]
    if sheet.sheet_state != "visible":
        raise ValueError(f"Sheet '{SHEET_NAME}' is hidden in {file_name}")

    return sheet


def read_excel_file(file_path: Union[Path, str]) -> List[Dict[str, object]]:
    """
    Read one Excel file and split sheets into tables separated by empty rows.

    The parsing behavior intentionally follows the original implementation.
    """
    file_path = Path(file_path)
    print("\nReading:", file_path)

    workbook = load_workbook(file_path, data_only=True, keep_links=False)
    tables: List[Dict[str, object]] = []
    seen_tables = set()

    sheet = select_sheet(workbook, file_path.name)
    sheet_name = sheet.title

    print("Sheet:", sheet_name)
    blocks = []
    current = []
    current_start_row = 0

    for row_index in range(1, sheet.max_row + 1):
        row = visible_row_values(sheet, row_index)
        if is_nonempty_row(row):
            if not current:
                current_start_row = row_index
            current.append(row)
        else:
            if current:
                blocks.append((current_start_row, row_index - 1, current))
                current = []
                current_start_row = 0

    if current:
        blocks.append((current_start_row, sheet.max_row, current))

    for start_row, end_row, block in blocks:
        if len(block) < 2:
            print("Small block skipped:", file_path.name, "/", sheet_name, f"rows {start_row}-{end_row}")
            continue

        headers = list(block[0])

        while headers and (headers[-1] is None or str(headers[-1]).strip() == ""):
            headers.pop()

        column_count = len(headers)

        data = []
        for row in block[1:]:
            data.append(list(row[:column_count]))

        if not has_meaningful_table_data(headers, data):
            print("Blank table skipped:", file_path.name, "/", sheet_name, f"rows {start_row}-{end_row}")
            continue

        signature = table_signature(headers, data)
        if signature in seen_tables:
            print("Duplicate table skipped:", file_path.name, "/", sheet_name, f"rows {start_row}-{end_row}")
            continue
        seen_tables.add(signature)

        print("Table read:", file_path.name, "/", sheet_name, f"rows {start_row}-{end_row}")
        tables.append(
            {
                "source": file_path.name,
                "sheet": sheet_name,
                "headers": headers,
                "rows": data,
            }
        )

    return tables


def safe_text(value: object) -> str:
    """Convert missing cell values to empty strings and preserve Unicode text."""
    return "" if value is None else str(value)


def tables_by_source(all_tables: Iterable[Dict[str, object]]) -> OrderedDict[str, List[Dict[str, object]]]:
    grouped: OrderedDict[str, List[Dict[str, object]]] = OrderedDict()
    for table in all_tables:
        source = safe_text(table.get("source"))
        grouped.setdefault(source, []).append(table)
    return grouped


def estimate_column_widths(headers: List[object], rows: List[List[object]], max_total: float) -> List[float]:
    """Calculate stable, readable table column widths."""
    column_count = max(1, len(headers))
    weights = []

    for column_index in range(column_count):
        values = [safe_text(headers[column_index])]
        values.extend(safe_text(row[column_index]) if column_index < len(row) else "" for row in rows)
        weights.append(max(8, min(40, max(len(value) for value in values))))

    total_weight = sum(weights) or column_count
    return [max_total * weight / total_weight for weight in weights]


def get_summary_row_name(source: str) -> str:
    """Return the hand-editable label for the final 3x2 department table."""
    return SUMMARY_ROW_NAMES.get(source, "")


def add_word_summary_table(document: Document, source: str) -> None:
    """
    Add the 3-column table after each department.
    Row 1: "Количество"; row 2: the number of incidents (when service checks are loaded).
    Then one row per incident: dates (created - completed) and the description (Outcome).
    """
    incidents = SERVICE_INCIDENTS.get(source)

    if incidents is None:
        # No service checks for this block: the original empty 3x2 table.
        summary_table = document.add_table(rows=2, cols=3)
        summary_table.style = "Table Grid"
        summary_table.autofit = True
        summary_table.cell(0, 1).text = "Количество"
        summary_table.cell(1, 0).text = get_summary_row_name(source)
        document.add_paragraph()
        return

    # Row 0: "Количество" and, in the cell to its right, the number of incidents.
    # Then one row per incident: dates (created - completed) and the description.
    summary_table = document.add_table(rows=1 + len(incidents), cols=3)
    summary_table.style = "Table Grid"
    summary_table.autofit = True

    summary_table.cell(0, 0).text = get_summary_row_name(source)
    summary_table.cell(0, 1).text = "Количество"
    summary_table.cell(0, 2).text = str(len(incidents))

    for offset, incident in enumerate(incidents, start=1):
        summary_table.cell(offset, 0).text = incident["dates"]
        merged = summary_table.cell(offset, 1).merge(summary_table.cell(offset, 2))
        merged.text = incident["description"]
    document.add_paragraph()


def build_pdf_summary_table(source: str, available_width: float, header_style: ParagraphStyle, cell_style: ParagraphStyle) -> Table:
    """Build the empty 3-column, 2-row PDF table required after each department."""
    incidents = SERVICE_INCIDENTS.get(source)

    if incidents is None:
        # No service checks for this block: the original empty 3x2 table.
        pdf_rows = [
            [
                Paragraph("", cell_style),
                Paragraph("Количество", header_style),
                Paragraph("", cell_style),
            ],
            [
                Paragraph(get_summary_row_name(source), cell_style),
                Paragraph("", cell_style),
                Paragraph("", cell_style),
            ],
        ]
    else:
        # Row 0: "Количество" with the number of incidents in the cell to its right.
        pdf_rows = [
            [
                Paragraph(get_summary_row_name(source), cell_style),
                Paragraph("Количество", header_style),
                Paragraph(str(len(incidents)), cell_style),
            ]
        ]
        # One row per incident: dates in the first cell, description spanning the other two.
        for incident in incidents:
            pdf_rows.append(
                [
                    Paragraph(incident["dates"], cell_style),
                    Paragraph(incident["description"], cell_style),
                    "",
                ]
            )
    span_from = 1 if incidents is not None else len(pdf_rows)

    pdf_table = Table(
        pdf_rows,
        colWidths=[available_width / 3] * 3,
        repeatRows=1,
        splitByRow=True,
        hAlign="LEFT",
    )
    pdf_table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                ("FONTNAME", (0, 0), (-1, -1), "ReportFont"),
                ("FONTNAME", (1, 0), (1, 0), "ReportFont-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]
            + [("SPAN", (1, row), (2, row)) for row in range(span_from, len(pdf_rows))]
        )
    )
    return pdf_table


def create_word(all_tables: List[Dict[str, object]]) -> None:
    """Create report.docx from the shared all_tables data."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    document = Document()
    section = document.sections[0]
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)

    title = document.add_heading(REPORT_TITLE, level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for source, tables in tables_by_source(all_tables).items():
        department_title = FILE_TITLES.get(source, source)
        document.add_heading(department_title, level=2)

        for table_data in tables:
            headers = list(table_data.get("headers", []))
            rows = list(table_data.get("rows", []))
            column_count = max(1, len(headers))

            word_table = document.add_table(rows=1, cols=column_count)
            word_table.style = "Table Grid"
            word_table.autofit = True

            header_cells = word_table.rows[0].cells
            for index in range(column_count):
                paragraph = header_cells[index].paragraphs[0]
                run = paragraph.add_run(safe_text(headers[index]) if index < len(headers) else "")
                run.bold = True

            for row in rows:
                cells = word_table.add_row().cells
                for index in range(column_count):
                    cells[index].text = safe_text(row[index]) if index < len(row) else ""

            document.add_paragraph()

        if INCLUDE_SUMMARY_TABLES:
            add_word_summary_table(document, source)

    document.save(WORD_OUTPUT_FILE)
    print("\nWord created:", WORD_OUTPUT_FILE)


def find_font_file(candidates: Iterable[Path]) -> Optional[Path]:
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def register_unicode_fonts() -> tuple[str, str]:
    """Register a TrueType font with Cyrillic support for ReportLab."""
    regular_font = find_font_file(
        [
            Path("C:/Windows/Fonts/arial.ttf"),
            Path("/Library/Fonts/Arial.ttf"),
            Path("/System/Library/Fonts/Supplemental/Arial.ttf"),
            Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        ]
    )
    bold_font = find_font_file(
        [
            Path("C:/Windows/Fonts/arialbd.ttf"),
            Path("/Library/Fonts/Arial Bold.ttf"),
            Path("/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
            Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ]
    )

    if regular_font is None or bold_font is None:
        raise FileNotFoundError("No Unicode TrueType font found for PDF generation.")

    pdfmetrics.registerFont(TTFont("ReportFont", str(regular_font)))
    pdfmetrics.registerFont(TTFont("ReportFont-Bold", str(bold_font)))
    return "ReportFont", "ReportFont-Bold"


def create_pdf(all_tables: List[Dict[str, object]]) -> None:
    """Create report.pdf from the shared all_tables data."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    normal_font, bold_font = register_unicode_fonts()

    document = SimpleDocTemplate(
        str(PDF_OUTPUT_FILE),
        pagesize=landscape(A4),
        rightMargin=28,
        leftMargin=28,
        topMargin=36,
        bottomMargin=36,
    )

    styles = getSampleStyleSheet()
    cell_style = ParagraphStyle(
        "CellStyle",
        parent=styles["BodyText"],
        fontName=normal_font,
        fontSize=8,
        leading=10,
        wordWrap="CJK",
    )
    header_cell_style = ParagraphStyle(
        "HeaderCellStyle",
        parent=cell_style,
        fontName=bold_font,
    )
    report_title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Heading1"],
        fontName=bold_font,
        fontSize=18,
        leading=22,
        alignment=TA_CENTER,
        spaceAfter=18,
    )
    file_title_style = ParagraphStyle(
        "FileTitleStyle",
        parent=styles["Heading2"],
        fontName=bold_font,
        fontSize=13,
        leading=16,
        spaceBefore=12,
        spaceAfter=8,
    )

    content = [Paragraph(REPORT_TITLE, report_title_style)]
    available_width = landscape(A4)[0] - document.leftMargin - document.rightMargin

    for source, tables in tables_by_source(all_tables).items():
        content.append(Paragraph(FILE_TITLES.get(source, source), file_title_style))

        for table_data in tables:
            headers = list(table_data.get("headers", []))
            rows = list(table_data.get("rows", []))
            column_count = max(1, len(headers))

            pdf_rows = [
                [
                    Paragraph(safe_text(headers[index]) if index < len(headers) else "", header_cell_style)
                    for index in range(column_count)
                ]
            ]

            for row in rows:
                pdf_rows.append(
                    [
                        Paragraph(safe_text(row[index]) if index < len(row) else "", cell_style)
                        for index in range(column_count)
                    ]
                )

            column_widths = estimate_column_widths(headers, rows, available_width)
            pdf_table = Table(
                pdf_rows,
                colWidths=column_widths,
                repeatRows=1,
                splitByRow=True,
                hAlign="LEFT",
            )
            pdf_table.setStyle(
                TableStyle(
                    [
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                        ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
                        ("FONTNAME", (0, 0), (-1, 0), bold_font),
                        ("FONTNAME", (0, 1), (-1, -1), normal_font),
                        ("FONTSIZE", (0, 0), (-1, -1), 8),
                        ("VALIGN", (0, 0), (-1, -1), "TOP"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 4),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                        ("TOPPADDING", (0, 0), (-1, -1), 3),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                    ]
                )
            )

            content.append(pdf_table)
            content.append(Spacer(1, 14))

        if INCLUDE_SUMMARY_TABLES:
            content.append(build_pdf_summary_table(source, available_width, header_cell_style, cell_style))
            content.append(Spacer(1, 14))

    document.build(content)
    print("\nPDF created:", PDF_OUTPUT_FILE)


DATABASE_FILE = OUTPUT_DIR / "database.xlsx"


def update_database(all_tables: List[Dict[str, object]], month: int) -> None:
    """Add or replace this month's sheet (e.g. '08_Август') in output/database.xlsx for analyze.py."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    sheet_title = f"{month:02d}_{MONTHS_RU[month - 1]}"

    if DATABASE_FILE.exists():
        workbook = load_workbook(DATABASE_FILE)
    else:
        workbook = Workbook()
        workbook.remove(workbook.active)
    if sheet_title in workbook.sheetnames:
        del workbook[sheet_title]
    sheet = workbook.create_sheet(sheet_title)

    for source, tables in tables_by_source(all_tables).items():
        sheet.append([FILE_TITLES.get(source, source).lstrip("• \t").strip()])  # department title row
        for table in tables:
            sheet.append(list(table["headers"]))
            for row in table["rows"]:
                sheet.append(list(row))
            sheet.append([])
        sheet.append([])

    workbook._sheets.sort(key=lambda s: s.title)  # keep the months in order
    workbook.save(DATABASE_FILE)
    print("Database updated:", DATABASE_FILE, "->", sheet_title)


def main() -> None:
    global REPORT_TITLE, SHEET_NAME, FILE_TITLES, EXCEL_FILES, SERVICE_INCIDENTS

    config = read_config()
    REPORT_TITLE = str(config["report_title"])
    SHEET_NAME = str(config["sheet_name"])
    FILE_TITLES = dict(config["file_titles"])
    EXCEL_FILES = list(config["excel_files"])

    # One period for the whole report (conf.txt: PERIOD_MODE / DATE_FROM / DATE_TO ...).
    period = load_period(config["raw"])
    if period.mode == "month":
        SHEET_NAME = MONTHS_EN[period.month - 1].capitalize()
    print("Report period:", period.describe(), f"({period.mode})")
    if period.mode != "month":
        print(f"NOTE: Report.xlsx and Report_ES.xlsx are read from the monthly sheet '{SHEET_NAME}' "
              f"(MONTH in conf.txt); the Information Security data and the service checks "
              f"follow the whole period.")

    # Incidents for the final tables of the Internal / Information Security blocks.
    SERVICE_INCIDENTS = load_incidents(config["raw"], period, SERVICE_CHECK_SHEETS) or {}

    all_tables: List[Dict[str, object]] = []
    for file_path in find_excel_files():
        all_tables.extend(read_excel_file(file_path))

    print("\nTables collected:", len(all_tables))
    create_word(all_tables)
    create_pdf(all_tables)

    # database.xlsx keeps one sheet per month for analyze.py, so only single-month runs update it.
    if period.mode == "month":
        update_database(all_tables, period.month)


if __name__ == "__main__":
    main()
    
