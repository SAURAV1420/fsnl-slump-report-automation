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
- **Standalone interactive reporting dashboard (`slump_report_viewer.html`)**
  - Works offline in any modern browser with zero external CDN or framework dependencies (pure HTML/CSS/SVG/JS with light/dark theme toggle).
  - **Dynamic KPIs:** Records shown/unique dates, average slump (with min–max and std dev), average paste flow, paste density coverage, UG/PD pressure averages, and mixer load with OPC/PPC split.
  - **Multi-parameter filtering:** Real-time text search, cement type (`OPC`/`PPC`), GBFS:Cement ratio, chronological date range (`From`/`To`), and quick operational filters (with remarks, missing density, slump outside 230–245 mm, high UG pressure ≥ 21 kg/cm², zero PD pressure).
  - **Operational performance analysis:** Interactive SVG daily trend chart (with overall average line and hover tooltips), GBFS:Cement ratio performance bar chart (metric selector across 7 parameters), OPC vs PPC comparison table with visual bars, and auto-calculated highlights/data-quality callouts.
  - **Sortable table & CSV export:** Click any column header to sort (handles `DD/MM/YYYY` dates, numbers, nulls, and text) and export the currently filtered subset directly to CSV.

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
