from pathlib import Path 

# Month for the report 

REPORT_MONTH = 7
REPORT_YEAR = 2026


# First Excel 

#INPUT_FILE_1 = Path(r"T:/Information Security/REPORTS/2026 Law enforcement operational statistics.xlsx")

INPUT_FILE_1 = Path(r"T:/Information Security/REPORTS/2026 Law enforcement operational statistics SD-006-09.xlsx")



# Second Excel
 
INPUT_FILE_2 = Path(r"T:/Information Security/REPORTS/DLP_&_CALLCENTRE INCIDENT.xlsx") 


OUTPUT_FILE = Path(r"C:\Users\irstepanyan\Desktop\Reporting\report-sofi\newExel\output\Result_rep.xlsx")


def check_inputs():
    missing = [p for p in (INPUT_FILE_1, INPUT_FILE_2) if not p.exists()]
    if missing:
        lines = "\n".join(f"  - {p}" for p in missing)
        hint = ""
        for p in missing:
            if not p.parent.exists():
                hint += f"\nFolder not reachable: {p.parent} (is the T: drive connected?)"
            else:
                names = ", ".join(x.name for x in p.parent.glob("*.xlsx"))
                hint += f"\nFiles actually in {p.parent}: {names}"
        raise FileNotFoundError(f"Input files not found:\n{lines}{hint}")
