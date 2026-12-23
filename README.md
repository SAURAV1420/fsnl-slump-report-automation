# FSNL Slump Report Automation

Python data-correction, Excel/CSV synchronization, and interactive reporting tool for industrial paste-fill slump test logs.

This project consolidates **99 paste test records** across **15 columns** digitized from **9 scanned log sheets** (12/08/2026 – 07/09/2026) into validated Excel and CSV outputs, paired with a standalone browser viewer for filtering and inspecting operational metrics.

> **Note:** The 9 raw scanned log sheet images are intentionally excluded from this repository via `.gitignore`.

## Dataset Snapshot

| Metric | Value |
| --- | --- |
| Total records | 99 |
| Columns | 15 |
| Date range | 12/08/2026 – 07/09/2026 (21 unique dates) |
| Cement split | 54 OPC / 45 PPC |
| GBFS:Cement ratios | 10 distinct ratios (`9:1`, `7:2`, `8:1`, `8:1.5`, `8:2`, `7:2.5`, `8:2.5`, `7:1.5`, `7:3`, `9:1.5`) |
| Slump (mm) | 220 – 255 mm (avg: 235.9 mm) |
| Paste flow (m³/hr) | 170 – 273 m³/hr (avg: 209.0 m³/hr) |
| Paste density populated | 86 / 99 records |
| Remarks captured | 60 / 99 records |

## Repository Structure

```text
fsnl-slump-report-automation/
├── update_slump_report.py    # Rebuilds formatted Excel & CSV files from verified log entries
├── sync_slump_report.py      # Bidirectional XLSX <-> CSV sync with exact value verification
├── slump_report_viewer.html  # Standalone interactive report viewer (zero external dependencies)
├── SLUMP REPORT.xlsx         # Formatted Excel workbook (frozen header, borders, text-safe cols)
├── SLUMP REPORT.csv          # UTF-8 CSV mirror verified against Sheet1
├── requirements.txt          # Python dependency (openpyxl)
└── .gitignore                # Excludes raw log sheet images and local artifacts
```

## Key Features

- **Format-safe Excel generation (`update_slump_report.py`)**
  - Rebuilds `Sheet1` in `SLUMP REPORT.xlsx` with styled headers, borders, column widths, and frozen header row (`A2`).
  - Explicitly formats date, time, and GBFS:Cement ratio columns as text (`@`) so spreadsheet software does not misinterpret ratios (e.g., `9:1` → `09:01`) or dates.
  - Writes a synchronized UTF-8 mirror to `SLUMP REPORT.csv`.
- **Bidirectional sync & integrity check (`sync_slump_report.py`)**
  - Provides `xlsx_to_csv()`, `csv_to_xlsx()`, and `verify_match()` helpers.
  - Re-casts numeric columns cleanly during CSV → Excel import while preserving text formatting on date, time, and ratio fields.
  - Compares every cell between `Sheet1` in the workbook and the CSV file to confirm exact parity (`Files match: True`).
- **Standalone interactive viewer (`slump_report_viewer.html`)**
  - Works offline in any modern browser with zero external CDN or framework dependencies.
  - Supports real-time text search (date, time, remarks), cement-type filter (`OPC`/`PPC`), dynamic GBFS:Cement ratio filter, and responsive sticky-header/first-column table navigation.
  - Dynamically recalculates KPI cards (shown/total count, average slump, average paste flow, OPC/PPC split) as filters change.

## Quick Start

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Rebuild Excel & CSV outputs

```bash
python3 update_slump_report.py
```

### 3. Sync and verify parity

```bash
python3 sync_slump_report.py
```

Expected output:

```text
Files match: True
```

### 4. Open the interactive viewer

Open `slump_report_viewer.html` directly in any web browser — no server required.

## Notes

- `update_slump_report.py` loads the existing `SLUMP REPORT.xlsx` workbook and refreshes `Sheet1` in place, preserving any additional workbook sheets.
- In `slump_report_viewer.html`, the embedded table contains all 99 records matching `SLUMP REPORT.csv` for instant zero-CORS local viewing.
