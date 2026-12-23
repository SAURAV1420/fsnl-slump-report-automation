import csv
from pathlib import Path
import openpyxl

BASE_DIR = Path(__file__).resolve().parent
XLSX_PATH = BASE_DIR / "SLUMP REPORT.xlsx"
CSV_PATH = BASE_DIR / "SLUMP REPORT.csv"
SHEET_NAME = "Sheet1"


def xlsx_to_csv(xlsx_path: Path = XLSX_PATH, csv_path: Path = CSV_PATH) -> None:
    """Export Sheet1 from the Excel workbook to a UTF-8 CSV file."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[SHEET_NAME]
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow(["" if v is None else v for v in row])


def csv_to_xlsx(csv_path: Path = CSV_PATH, xlsx_path: Path = XLSX_PATH) -> None:
    """Import CSV data into Sheet1 while keeping date, time, and ratio as text."""
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[SHEET_NAME]
    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row)

    with open(csv_path, "r", encoding="utf-8") as f:
        for r_idx, row in enumerate(csv.reader(f), start=1):
            for c_idx, val in enumerate(row, start=1):
                if r_idx > 1 and val != "" and c_idx not in (2, 3, 4, 5, 15):
                    val = float(val) if "." in val else int(val)
                cell = ws.cell(r_idx, c_idx, None if val == "" else val)
                if r_idx > 1 and c_idx in (2, 3, 5):
                    cell.number_format = "@"

    wb.save(xlsx_path)


def verify_match(xlsx_path: Path = XLSX_PATH, csv_path: Path = CSV_PATH) -> bool:
    """Return True if Sheet1 in XLSX and the CSV file have identical cell values."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[SHEET_NAME]
    xlsx_rows = [
        ["" if v is None else str(v) for v in row]
        for row in ws.iter_rows(values_only=True)
    ]

    with open(csv_path, encoding="utf-8") as f:
        csv_rows = list(csv.reader(f))

    return xlsx_rows == csv_rows


if __name__ == "__main__":
    xlsx_to_csv()
    print("Files match:", verify_match())
