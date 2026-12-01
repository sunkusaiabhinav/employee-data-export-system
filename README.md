# Data Export API

Run the API from this folder:

```powershell
.\venv\Scripts\python -m pip install -r requirements.txt
.\venv\Scripts\python -m uvicorn main:app --reload
```

Send a `POST` request to `http://127.0.0.1:8000/api/export` with a JSON body. The API returns the generated file as a download. Interactive API documentation is available at `http://127.0.0.1:8000/docs`; `GET /health` checks that the service is running.

Example request:

```json
{
  "format": "xlsx",
  "filename": "employees",
  "title": "Employee Report",
  "data": [
    {
      "employee_id": "EMP001",
      "name": "Arjun Reddy",
      "department": "Engineering",
      "salary": 65000
    },
    {
      "employee_id": "EMP002",
      "name": "Priya Sharma",
      "department": "Human Resources",
      "salary": 45000
    }
  ],
  "style": {
    "header_background": "#1F4E78",
    "header_color": "#FFFFFF",
    "alternate_row_background": "#F2F2F2",
    "font_name": "Calibri",
    "font_size": 10,
    "alignment": "center",
    "freeze_header": true,
    "auto_filter": true,
    "column_widths": {
      "name": 24
    },
    "column_labels": {
      "employee_id": "Employee ID"
    }
  }
}
```

Supported `format` values are `xlsx`, `csv`, `pdf`, and `all`. Use `all` to download a ZIP containing all three formats from one payload. Excel and PDF support visual styles. CSV is plain text, so its options are `csv_options.delimiter` (one character) and `csv_options.include_bom` (boolean). PDF styles include `pdf_font` (`Helvetica`, `Times-Roman`, or `Courier`), `pdf_font_size` (5-14), and `pdf_orientation` (`landscape` or `portrait`). Column widths can be set between 1 and 80. Records may have different fields; the export includes all encountered fields and leaves missing cells blank. Requests support 1-10,000 records.
