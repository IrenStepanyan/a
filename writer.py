from openpyxl import Workbook 
  
  
def write_simple_table(ws, start_row, title, rows): 
  
    ws.cell(start_row, 1).value = title 
    ws.cell(start_row, 2).value = "Количество" 
  
    ws.cell(start_row + 1, 1).value = "-" 
    ws.cell(start_row + 1, 2).value = len(rows) 
  
    current = start_row + 2 
  
    for item in rows: 
  
        date_cell = ws.cell(current, 1)
        date_cell.value =str(item["date"])

        ws.cell(current, 2).value = str(item["text"])
  
        current += 1 
  
    return current + 2 
  
  
def create_report(output_file, 
                  request_data, 
                  security_data): 

    output_file.parent.mkdir(parents=True, exist_ok=True)
  
    wb = Workbook() 
    ws = wb.active 
    ws.title = "Monthly Report" 
  
    # ---------- Requests ---------- 
  
    ws["A1"] = "" 
    ws["B1"] = "Количество заявок" 
    ws["C1"] = "Данные абонента" 
  
    ws["A2"] = "Заявки, полученные от правоохранительных органов" 
    ws["B2"] = request_data["total"] 
    ws["C2"] = request_data["abon"] 
  
    row = 5 
  
    # ---------- DLP ---------- 
  
    row = write_simple_table( 
        ws, 
        row, 
        "Мониторинг DLP", 
        security_data["dlp"] 
    ) 
  
    # ---------- User Complaint ---------- 
  
    row = write_simple_table( 
        ws, 
        row, 
        "Жалоба пользователя", 
        security_data["complaint"] 
    ) 
  
    # ---------- DWS ---------- 
  
    write_simple_table( 
        ws, 
        row, 
        "DWS нарушения", 
        security_data["dws"] 
    ) 
  
    wb.save(output_file) 