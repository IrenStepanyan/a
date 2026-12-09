from openpyxl import load_workbook 
from config import INPUT_FILE_1, REPORT_MONTH, REPORT_YEAR
import re
  

def extrct_month_from_week(value):
    if not value:
        return None
    if hasattr(value, "month"):                     # real date cell
        return [value.month, value.year]
    first_date = re.split(r"\s*[-–—]\s*", str(value).strip())[0]
    numbers = re.findall(r"\d+", first_date)
    if len(numbers) < 3:
        return None
    return [int(numbers[1]), int(numbers[2])]
  
def read_requests(): 
  
    wb = load_workbook(INPUT_FILE_1, data_only=True) 
    ws = wb["weekly"] 
  
    headers = {} 
  
    for cell in ws[1]: 
        headers[cell.value] = cell.column 
  
    date_col = headers["ավսաթիվ/date"] 
    total_col = headers["Ընդհամենը"] 
    abon_col = headers["Համար/աբոն"] 
  
    total_sum = 0 
    abon_sum = 0 
  
    for row in range(2, ws.max_row + 1): 
  
        value = ws.cell(row, date_col).value 
  
        if not value: 
            continue 
  
        data = extrct_month_from_week(value)
        if data is None or data[0] != REPORT_MONTH or data[1] != REPORT_YEAR:
            continue
  
        total_sum += ws.cell(row, total_col).value or 0 
        abon_sum += ws.cell(row, abon_col).value or 0 
  
    return { 
        "total": total_sum, 
        "abon": abon_sum 
    } 