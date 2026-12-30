# Automated Multi-Sheet Excel Sales Reporting Pipeline

A modular Python pipeline that transforms messy, multi-tab monthly sales exports into a validated, executive-ready Excel workbook and an unmatched-record audit log—replacing hours of manual spreadsheet cleanup with a single command.

## The Business Problem

Small and mid-sized businesses frequently export monthly orders across separate tabs with inconsistent formatting:
* Duplicate order IDs inflating revenue totals
* Mixed currency strings (`₹12,000`, `N/A`, negative refunds) stored as text
* Conflicting date formats (`YYYY-MM-DD` mixed with `DD/MM/YYYY`) that break Excel pivot tables
* Orphan product IDs missing from the master product catalog

This pipeline automates the entire **extract → audit → clean → validate → report** workflow in seconds.

## Pipeline Outputs

Running the script generates two deliverables in `outputs/`:

1. **`client_sales_report.xlsx`** (3 auto-formatted tabs with frozen headers and auto-fitted column widths):
   * `Cleaned_Orders`: Deduplicated, type-safe master dataset with normalized cities, currencies, and dates.
   * `City_KPI`: Revenue, average order value (AOV), and order count ranked by top-performing cities.
   * `Monthly_Pivot`: Chronologically ordered category-by-month revenue matrix with row and column totals.
2. **`unmatched_orders.csv`**: Isolated exception report flagging orders whose `product_id` failed to match the product catalog (UTF-8-SIG encoded for direct Excel compatibility).

## Before & After

| Raw Input (Messy Multi-Tab Export) | Automated Output (Formatted 3-Tab Report) |
| :---: | :---: |
| ![Raw Input](assets/before_raw_excel.png) | ![Formatted Output](assets/after_formatted_report.png) |

## Technical Highlights

* **Single-Pass Excel Ingestion**: Reads all source tabs in one `pd.read_excel(..., sheet_name=None)` call.
* **Safe Date Normalization**: Explicitly layers ISO (`%Y-%m-%d`) and DMY (`%d-%m-%Y`) parsing via `.fillna()` to eliminate silent month/day flips.
* **Defensive Join Validation**: Enforces `validate="many_to_one"` to prevent duplicate catalog keys from inflating revenue, and uses `indicator=True` to isolate unmatched records cleanly without false positives on blank fields.
* **Outlier & Null Handling**: Zeroes invalid negative amounts and imputes missing numeric values with the column median to resist outlier skew.
* **Client-Ready Formatting**: Uses `openpyxl` to freeze top header rows (`A2`) and dynamically auto-fit column widths across every sheet.

## Quickstart

```bash
# 1. Clone the repository
git clone [https://github.com/VijayKumar5777/excel-sales-reporting-pipeline.git](https://github.com/VijayKumar5777/excel-sales-reporting-pipeline.git)
cd excel-sales-reporting-pipeline

# 2. Create a virtual environment and install dependencies
python -m venv .venv
source .venv/bin/activate  # On Windows: .venv\Scripts\activate
pip install -r requirements.txt

# 3. Run the reporting pipeline
python src/sales_pipeline.py
```

## Project Structure

```text
excel-sales-reporting-pipeline/
├── assets/          # Before/After visual previews
├── data/            # Sample multi-sheet raw Excel workbook
├── outputs/         # Generated Excel report & unmatched CSV audit log
├── src/             # Modular Python ETL & reporting script
└── requirements.txt # Project dependencies
```

## Tech Stack

* **Python 3.10+**
* **Pandas** (ETL, data cleaning, aggregations, pivot tables)
* **OpenPyXL** (Multi-sheet Excel export, column auto-fitting, freeze panes)
* **Pathlib** (Cross-platform file path handling)
