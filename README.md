# Vigyan Dhara Report Generator

A FastAPI and React application for generating the Vigyan Dhara Excel reports.
The backend supports PAY-01, PAY-03, full overview, and e-PMS vs PFMS reports.

The application has two parts:

- **Backend:** FastAPI + Python
- **Frontend:** React + Vite

The user uploads an Excel source file, enters division-wise and category-wise budget allocations, generates the report, previews the generated Excel, and downloads the completed Excel file.

---

## 1. What you need to install

Install these applications on your computer:

### Required software

1. **Python 3.x**
2. **Node.js and npm**
3. A code editor such as **VS Code** (recommended)
4. **Microsoft Excel** or another application capable of opening `.xlsx` files

You do NOT need Jupyter Notebook to run the web application.

---

## 2. Project structure

Keep the project organized approximately as follows:

```text
Vigyan-Dhara-Report-Generator/
│
├── backend/
│   ├── main.py
│   ├── report_generators/
│   │   ├── report_generator.py
│   │   ├── epms_pfms_report.py
│   │   └── full_overview_report.py
│   ├── templates/                # all active Excel templates and support files
│   ├── tests/
│   │   └── test_pay03_agency.py
│   ├── requirements.txt
│   ├── uploads/                  # runtime uploads
│   └── outputs/                  # generated reports
│
├── frontend/
│   ├── package.json
│   ├── src/
│   ├── public/
│   └── ...
│
└── README.md
```

All report-generation modules are grouped in `backend/report_generators/`, and
all active Excel templates/support workbooks are grouped in `backend/templates/`.
The generators resolve those resources through the centralized templates path.

---

# 3. Backend setup

Open a terminal/Command Prompt and go to the backend folder.

```bash
cd backend
```

## Create a Python virtual environment

### Windows

```bash
python -m venv venv
```

Activate it:

```bash
venv\Scripts\activate
```

### Linux/macOS

```bash
python3 -m venv venv
source venv/bin/activate
```

After activation, you should see something similar to:

```text
(venv)
```

at the beginning of the terminal prompt.

---

## 4. Install Python packages

Install the packages required by the backend:

```bash
pip install fastapi uvicorn python-multipart openpyxl pandas
```

The application uses:

- `FastAPI` for the API
- `Uvicorn` to run the FastAPI server
- `python-multipart` for Excel file uploads and form data
- `openpyxl` for reading/writing Excel workbooks
- `pandas` for processing tabular source data

The backend imports FastAPI upload/form functionality and OpenPyXL, while the report generator uses OpenPyXL and pandas.

---

## 5. Required backend Excel files

The following active files must remain in `backend/` with their current names:

| File | Used by |
| --- | --- |
| `codes.xlsx` | Division and category classification |
| `Budget updated.xlsx` | Budget and allocation summaries |
| `Pay-01 templete.xlsx` | PAY-01 fallback template |
| `pay-03 templete.xlsx` | PAY-03 template |
| `e-PMS Booking templete.xlsx` | e-PMS vs PFMS report |
| `full_overview_sheet_templete.xlsx` | Full overview report |

### 5.1 `codes.xlsx`

This file contains the mapping/classification information used to determine divisions and categories.

Keep it in the backend directory:

```text
backend/
└── codes.xlsx
```

Do not rename or move these files unless the corresponding generator paths are
updated and tested.

### 5.2 Report template Excel

Keep all active templates in the backend directory. The report generators use
their existing filenames and `BASE_DIR`-relative paths.

---

# 6. Source Excel file

The source Excel file is **NOT required to be stored permanently in the backend**.

The user uploads it from the React frontend.

The backend accepts:

```text
.xlsx
.xlsm
```

files.

The source Excel should have the same basic structure as the current source Excel.

The important source fields include:

```text
Sanction No
Account Head
Credit Amount
```

The source sheet and header row are detected automatically rather than requiring a hardcoded source filename.

For example, these can all be uploaded:

```text
VD SanctionStatus (10.08.2026).xlsx
VD SanctionStatus (15.08.2026).xlsx
VD SanctionStatus Final.xlsx
```

The filename does not need to be hardcoded.

---

# 7. Start the backend

From the backend directory:

```bash
uvicorn main:app --host 127.0.0.1 --port 8000
```

You should see something similar to:

```text
Uvicorn running on http://127.0.0.1:8000
```

Keep this terminal open.

### Test the backend

Open a browser and go to:

```text
http://127.0.0.1:8000/
```

The response should be similar to:

```json
{
  "success": true,
  "message": "Vigyan Dhara Report Generator is running"
}
```

The backend also provides:

```text
GET  /template-metadata
POST /generate-report
GET  /preview/{report_id}
GET  /download/{report_id}
```

---

# 8. Frontend setup

Open a **second terminal**.

Go to the frontend directory:

```bash
cd frontend
```

Install the Node.js dependencies:

```bash
npm install
```

This installs the dependencies specified in the project's `package.json`.

---

# 9. Start the frontend

Run:

```bash
npm run dev
```

The Vite development server should start on:

```text
http://localhost:5173
```

Open that address in your browser.

The frontend is configured to communicate with the backend at:

```text
http://127.0.0.1:8000
```

The backend CORS configuration allows the frontend development origins:

```text
http://localhost:5173
http://127.0.0.1:5173
```

---

# 10. How to use the application

Once both servers are running:

### Step 1 — Upload Excel

Click:

```text
Upload Data Excel File
```

Select your source Excel file.

Supported formats:

```text
.xlsx
.xlsm
```

---

### Step 2 — Enter Division Budgets

The application loads the divisions from the report template metadata.

Enter the budget amount in **Crores (Cr)** for each division.

The frontend calculates the division budget total.

---

### Step 3 — Enter Category Budgets

Enter the budget amount in **Crores (Cr)** for each category.

The frontend calculates the category budget total.

---

### Step 4 — Check the totals

The following must be equal:

```text
Division Budget Total
=
Category Budget Total
```

If they are different, the application will not generate the report.

For example:

```text
Division Budget Total  = 100.00 Cr
Category Budget Total = 100.00 Cr
```

is valid.

But:

```text
Division Budget Total  = 100.00 Cr
Category Budget Total = 95.00 Cr
```

is invalid.

---

### Step 5 — Generate Report

Click:

```text
Generate Report
```

The frontend sends:

- uploaded source Excel
- division budgets
- category budgets

to:

```text
POST /generate-report
```

The backend saves the uploaded source file temporarily in the `uploads/` directory and generates the final Excel in the `outputs/` directory.

---

### Step 6 — Preview

After generation, click:

```text
Preview Excel
```

The frontend requests:

```text
GET /preview/{report_id}
```

and displays the generated workbook data.

---

### Step 7 — Download

Click:

```text
Download Filled Excel
```

The frontend requests:

```text
GET /download/{report_id}
```

and downloads the completed Excel report.

---

# 11. How the report is generated

The processing flow is:

```text
User selects Excel
        │
        ▼
React Frontend
        │
        │ Upload Excel
        │ Division Budgets
        │ Category Budgets
        ▼
FastAPI Backend
        │
        ▼
Save uploaded Excel
        │
        ▼
Read source Excel
        │
        ├── Sanction No
        ├── Account Head
        └── Credit Amount
        │
        ▼
Classification / Mapping
        │
        ├── Division
        └── Category
        │
        ▼
Report Template
        │
        ▼
Fill:
        ├── Division-wise values
        ├── Category-wise values
        ├── Sanction counts
        ├── Grand Total
        ├── Total Budget Allocation
        └── Balance
        │
        ▼
Generated Excel
        │
        ├── Preview
        └── Download
```

---

# 12. Important: source Excel can change

The application is designed so that the **uploaded source Excel does not have to have a fixed filename**.

For example:

```text
Source_August_10.xlsx
Source_August_15.xlsx
Source_August_20.xlsx
```

can all be uploaded as long as they follow the same source Excel structure.

The backend searches the workbook for the source sheet/header structure and reads the transaction data from the uploaded file.

The actual source amounts come from the uploaded Excel.

---

# 13. Support files vs uploaded file

There is an important difference between these files.

### Permanent/support files

These stay with the backend:

```text
codes.xlsx
Testing Sheet 12.08.2026xlsx.xlsx
```

### User input file

This is selected from the web application:

```text
Any valid source .xlsx/.xlsm file
```

### Generated file

The backend creates:

```text
Vigyan_Dhara_Report_<report_id>.xlsx
```

inside:

```text
outputs/
```

---

# 14. Running the project every time

You need **two terminals**.

## Terminal 1 — Backend

```bash
cd backend
```

Activate virtual environment:

```bash
venv\Scripts\activate
```

Start FastAPI:

```bash
uvicorn main:app --host 127.0.0.1 --port 8000
```

---

## Terminal 2 — Frontend

```bash
cd frontend
npm run dev
```

Then open:

```text
http://localhost:5173
```

---

# 15. Common problems

## Problem 1 — `uvicorn is not recognized`

Activate the virtual environment first:

```bash
venv\Scripts\activate
```

Then:

```bash
pip install uvicorn
```

Run:

```bash
python -m uvicorn main:app --host 127.0.0.1 --port 8000
```

---

## Problem 2 — `ModuleNotFoundError: No module named 'fastapi'`

Run:

```bash
pip install fastapi
```

---

## Problem 3 — `ModuleNotFoundError: No module named 'openpyxl'`

Run:

```bash
pip install openpyxl
```

---

## Problem 4 — `ModuleNotFoundError: No module named 'pandas'`

Run:

```bash
pip install pandas
```

---

## Problem 5 — Upload error / form data error

Make sure:

```bash
pip install python-multipart
```

is installed.

FastAPI uses multipart form handling for the uploaded Excel file.

---

## Problem 6 — Frontend cannot connect to backend

Check that the backend is running:

```text
http://127.0.0.1:8000/
```

Then check that the frontend is running:

```text
http://localhost:5173/
```

Do not close the backend terminal while using the frontend.

---

## Problem 7 — `codes.xlsx` not found

Make sure:

```text
codes.xlsx
```

is inside the backend directory.

Example:

```text
backend/
├── main.py
├── report_generator.py
└── codes.xlsx
```

---

## Problem 8 — Report template not found

Make sure the report template Excel is inside the backend directory.

Current configured template:

```text
Testing Sheet 12.08.2026xlsx.xlsx
```

---

## Problem 9 — Uploaded Excel is rejected

Only:

```text
.xlsx
.xlsm
```

are accepted by the current API.

Also make sure the source workbook contains the expected fields, especially:

```text
Sanction No
Account Head
Credit Amount
```

---

# 16. Important validation

The application checks that:

```text
Division Budget Total
=
Category Budget Total
```

before report generation.

The backend performs the same validation before expensive Excel processing.

The generated report also verifies the values written into the workbook.

---

# 17. Stopping the application

To stop either server, go to its terminal and press:

```text
Ctrl + C
```

Stop both:

```text
Backend → Ctrl + C
Frontend → Ctrl + C
```

---

# 18. Quick start

After the project has been installed once:

### Terminal 1

```bash
cd backend
venv\Scripts\activate
uvicorn main:app --host 127.0.0.1 --port 8000
```

### Terminal 2

```bash
cd frontend
npm run dev
```

Then open:

```text
http://localhost:5173
```

Upload the Excel → enter budgets → make sure the two totals match → Generate Report → Preview/Download.

---

## Project technology

### Backend

- Python
- FastAPI
- Uvicorn
- Pandas
- OpenPyXL

### Frontend

- React
- Vite
- JavaScript

### File processing

- Excel `.xlsx`
- Excel `.xlsm`

---

## Notes

- Keep `codes.xlsx` available to the backend.
- Keep the report template available to the backend.
- The source Excel is uploaded through the frontend.
- The source filename does not need to be fixed.
- Do not rename required source columns unless the backend is updated accordingly.
- Do not close the backend server while using the frontend.
- The generated reports are stored in the backend `outputs/` directory.
