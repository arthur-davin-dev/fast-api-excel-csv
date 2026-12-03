# Excel & CSV Import / Report API

A FastAPI application that imports sales data from an Excel file, validates every row with Pydantic, and exports the data as a styled Excel report or a CSV file.

## Features

- **Import** an `.xlsx` file with row-by-row validation (Pydantic) and a detailed error report for bad rows
- **Report**: download a styled Excel report with line totals and a TOTAL row (formulas included)
- **Export**: download the imported data as CSV
- Proper HTTP status codes and error handling with `HTTPException`
- Interactive documentation and testing with Swagger UI (`/docs`)

## Tech Stack

| Library | Purpose |
|---|---|
| FastAPI | Web framework |
| Pydantic | Request / row validation |
| openpyxl | Reading `.xlsx` uploads |
| xlsxwriter | Building the styled Excel report |
| pandas | CSV export |
| python-multipart | File upload support |

## Project Structure

```
fast-api-excel-csv-Import-report/
├── app/
│   ├── __init__.py
│   ├── main.py                  # FastAPI app, router registration
│   ├── routers/
│   │   ├── __init__.py
│   │   ├── excel.py             # POST /excel/import, GET /excel/report
│   │   └── csv_export.py        # GET /csv/export
│   ├── schemas/
│   │   ├── __init__.py
│   │   └── sale.py              # SaleRow, RowError, ImportResult
│   └── services/
│       ├── __init__.py
│       ├── excel_service.py     # Excel parsing + report building
│       └── store.py             # In-memory data store
├── make_sample.py               # Generates sample_sales.xlsx for testing
├── requirements.txt
└── README.md
```

## Setup

**Requirements:** Python 3.12 or newer.

```bash
# 1. Clone the repository
git clone <https://github.com/arthur-davin-dev/fast-api-excel-csv>
cd fast-api-excel-csv-Import-report

# 2. Create and activate a virtual environment
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt
```

## Run

Always run from the project root (the folder that contains `app/`):

```bash
fastapi dev app/main.py
```

- API: http://127.0.0.1:8000
- Swagger UI: http://127.0.0.1:8000/docs

> No Docker Compose is needed: data is stored in memory, so there is no external service. Data resets whenever the server restarts.

## Excel File Format

The uploaded `.xlsx` file must have a header row with these columns (case-insensitive, any order):

| Column | Type | Rule |
|---|---|---|
| `product` | text | not empty |
| `category` | text | not empty |
| `quantity` | integer | greater than 0 |
| `unit_price` | number | 0 or more |
| `sale_date` | date | a real Excel date |

Generate a sample file (it contains 3 valid and 3 deliberately invalid rows):

```bash
python make_sample.py
```

## API Endpoints

| Method | Path | Description |
|---|---|---|
| POST | `/excel/import` | Upload an `.xlsx` file and validate each row |
| GET | `/excel/report` | Download a styled Excel report with totals |
| GET | `/csv/export` | Download the imported data as CSV |
| GET | `/` | Health check |

## Example Requests

### 1. Import an Excel file

```bash
curl -X POST http://127.0.0.1:8000/excel/import \
  -F "file=@sample_sales.xlsx"
```

Response (`201 Created`):

```json
{
  "total_rows": 6,
  "imported": 3,
  "failed": 3,
  "errors": [
    { "row": 5, "errors": ["quantity: Input should be greater than 0"] },
    { "row": 6, "errors": ["product: String should have at least 1 character"] },
    { "row": 7, "errors": ["unit_price: Input should be a valid number, unable to parse string as a number"] }
  ]
}
```

Row numbers match the row numbers in Excel (row 1 is the header).

### 2. Download the Excel report

```bash
curl -OJ http://127.0.0.1:8000/excel/report
```

Saves `sales_report.xlsx`: styled header, a `Line Total` column (`quantity × unit_price`), and a TOTAL row with `SUM` formulas.

### 3. Export CSV

```bash
curl -OJ http://127.0.0.1:8000/csv/export
```

Saves `sales.csv`.

## Error Handling

| Status | When |
|---|---|
| `201` | File imported (individual bad rows are reported in the body, not rejected) |
| `400` | Uploaded file is empty |
| `404` | `/excel/report` or `/csv/export` called before any data was imported |
| `415` | Uploaded file is not an `.xlsx` |
| `422` | Not a valid workbook, workbook is empty, or required columns are missing |

## Testing in Swagger UI

1. Open http://127.0.0.1:8000/docs
2. **POST /excel/import** → *Try it out* → choose `sample_sales.xlsx` → *Execute*
3. **GET /excel/report** → *Try it out* → *Execute* → *Download file*
4. **GET /csv/export** → *Try it out* → *Execute* → *Download file*

## Author

Your Name, `<arthur-davin-dev>`