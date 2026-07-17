# Excel Sheets Agent

A Streamlit app that combines multiple Excel, CSV, or TSV files into one downloadable sheet.

## Features

- Upload multiple files at once.
- Include every workbook sheet, only the first sheet, or a specific sheet name.
- Stack sheets row-by-row for standard consolidation.
- Merge sheets by a shared key column when each file has different columns for the same records.
- Optionally add `source_file` and `source_sheet` columns for traceability.
- Download the result as `.xlsx` or `.csv`.

## Run

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```
