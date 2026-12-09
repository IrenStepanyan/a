from datetime import datetime 
  
from openpyxl import load_workbook 
  
from config import INPUT_FILE_2, REPORT_MONTH, REPORT_YEAR
  
  
import re

def parse_month(value):
    if value is None:
        return None
    if isinstance(value, datetime):
        return (value.month, value.year)
    m = re.match(r"\s*(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})", str(value))
    if not m:
        return None
    return (int(m.group(2)), int(m.group(3)))
  
def clean_date(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")

    return str(value)
  

_WB = None
def collect_sheet(sheet_name, date_header, text_header):
    global _WB
    if _WB is None:
        _WB = load_workbook(INPUT_FILE_2, data_only=True)
    ws = _WB[sheet_name]
    headers = {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}
    date_col = headers[date_header.strip()]
    text_col = headers[text_header.strip()]
    rows = []
    for r in range(2, ws.max_row + 1):
        date = ws.cell(r, date_col).value
        data = parse_month(date)
        if data != (REPORT_MONTH, REPORT_YEAR):
            continue
        rows.append({"date": clean_date(date), "text": ws.cell(r, text_col).value or ""})
    return rows
  
  
def read_security(): 
  
    return { 
  
        "dlp": collect_sheet( 
            "DLP", 
            "Дата Инцидента", 
            "Проведенные работы" 
        ), 
  
        "complaint": collect_sheet( 
            "User Complaint", 
            "Дата запроса ", 
            "Информация о событии:" 
        ), 
  
        "dws": collect_sheet( 
            "DWS", 
            "Дата Инцидента", 
            "Проведенные работы" 
        ) 
  
    }