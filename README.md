# Excel Cleanup & Report Generator

A local Python automation tool that cleans messy Excel/CSV business exports and generates a structured Excel report with cleaned data, summary statistics, detected issues, and metadata.

This project is designed as a practical portfolio demo for Python-based office automation, Excel/CSV processing, data cleaning, and business reporting workflows.

---

## Business Problem

Small companies, freelancers, and office teams often export data from internal systems, accounting tools, CRM systems, order tools, or manually maintained spreadsheets.

These exports are often messy:

- inconsistent column names
- empty rows
- duplicate entries
- mixed date formats
- inconsistent number formats
- different status values
- missing invoice IDs or customer names
- invalid or suspicious values

Manually cleaning these files in Excel can be repetitive, error-prone, and time-consuming.

This tool automates that process locally and creates a structured Excel report that is easier to review and share.

---

## Example Input Problems

The demo data contains realistic spreadsheet problems such as:

| Problem Type | Example |
|---|---|
| Inconsistent date formats | `01.05.2026`, `2026-05-02`, `5/3/26` |
| German amount format | `1.200,50 €` |
| English amount format | `1,450.75` |
| Inconsistent status values | `paid`, `Paid`, `bezahlt`, `OFFEN`, `überfällig` |
| Extra whitespace | `  Weber Consulting  ` |
| Duplicate rows | repeated invoice entries |
| Missing values | missing invoice ID, customer name, amount |
| Invalid values | `invalid-date`, `abc`, negative or zero amounts |

---

## Features

- Load `.csv` and `.xlsx` input files
- Normalize messy column names
- Remove completely empty rows
- Trim whitespace from text fields
- Normalize status values
- Normalize date values
- Normalize amount values
- Remove duplicate rows
- Detect missing or suspicious values
- Generate a structured Excel workbook
- Create multiple report sheets:
  - `Cleaned Data`
  - `Summary`
  - `Issues Found`
  - `Metadata`
- Apply basic Excel formatting:
  - bold headers
  - autofilter
  - frozen top row
  - adjusted column widths
- Provide a simple CLI interface
- Include automated tests with `pytest`

---

## Generated Output

The tool generates an Excel workbook such as:

```text
examples/output/cleaned_report.xlsx
```

The workbook contains four sheets:

### 1. Cleaned Data

Contains the normalized and cleaned table with standard columns:

```text
invoice_id
customer_name
invoice_date
amount
status
department
```

### 2. Summary

Contains business-readable summary statistics:

```text
Input rows
Rows after cleaning
Duplicates removed
Rows with issues
Total amount
Count by status
Count by department
```

### 3. Issues Found

Lists rows with missing or suspicious values, for example:

```text
missing_invoice_id
missing_customer_name
invalid_invoice_date
invalid_amount
suspicious_amount
unknown_status
```

### 4. Metadata

Contains traceability information:

```text
Input file
Output file
Processed at
Tool version
Rows before cleaning
Rows after cleaning
Duplicates removed
Issues found
```

---

## Example CLI Output

```text
Excel Cleanup & Report Generator
--------------------------------
Version: 1.0.0
Input file:  examples\messy_invoices.csv
Output file: examples\output\cleaned_report.xlsx

Processing completed successfully.

Rows loaded: 20
Rows after cleaning: 19
Duplicates removed: 1
Rows with issues: 12
Total amount: 20752.89

Report created:
examples\output\cleaned_report.xlsx
```

---

## Installation

### 1. Clone the repository

```powershell
git clone https://github.com/your-username/excel-cleanup-report-generator.git (placeholder link)
cd excel-cleanup-report-generator
```


### 2. Create a virtual environment

```powershell
python -m venv .venv
```

### 3. Activate the virtual environment

```powershell
.\.venv\Scripts\Activate.ps1
```

If PowerShell blocks script execution, run:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
.\.venv\Scripts\Activate.ps1
```

### 4. Install dependencies

```powershell
python -m pip install -r requirements.txt
```
---

## Quickstart on Windows

For Windows users, the project includes simple batch scripts.

### 1. Setup

Double-click:

```text
setup_windows.bat
```

or run:

```powershell
.\setup_windows.bat
```

This will:

- create or reuse the virtual environment
- install the required dependencies
- run the test suite

### 2. Start the Desktop Interface

Double-click:

```text
start_gui.bat
```

or run:

```powershell
.\start_gui.bat
```

This opens the branded desktop interface for selecting an input file and generating the Excel report.

### 3. Run the Example Report

Double-click:

```text
run_example.bat
```

or run:

```powershell
.\run_example.bat
```

This generates an example report from:

```text
examples/messy_invoices.csv
```

and saves it to:

```text
examples/output/cleaned_report.xlsx
```

---

## Desktop Interface

The project includes a simple Tkinter-based desktop interface.

The GUI allows users to:

- select a `.csv` or `.xlsx` input file
- choose an output `.xlsx` report path
- generate the cleaned Excel report
- view a processing summary
- use the tool without typing CLI commands

The interface is branded for Velnic Automation and supports local-first processing. Files are processed on the user's machine and are not uploaded anywhere.

---

## Usage

Run the tool with a CSV input file:

```powershell
$env:PYTHONPATH="src"
python -m excel_cleanup_report --input examples\messy_invoices.csv --output examples\output\cleaned_report.xlsx
```

Run the tool with an Excel input file:

```powershell
$env:PYTHONPATH="src"
python -m excel_cleanup_report --input examples\messy_invoices.xlsx --output examples\output\cleaned_report_from_xlsx.xlsx
```

---

## Example Data

The repository includes synthetic example data:

```text
examples/messy_invoices.csv
examples/messy_invoices.xlsx
```

The data is fictional and created only for demonstration purposes.

---

## Data Protection Note

This tool runs locally on the user's machine.

Input files are not uploaded to any server, cloud platform, or external API. This makes the approach suitable for local office workflows and sensitive business spreadsheets.

---

## Hinweis für deutsche Unternehmen

Dieses Tool zeigt beispielhaft, wie lokale Python-Automatisierung kleine Unternehmen, Büros und interne Verwaltungsprozesse unterstützen kann.

Typische Anwendungsfälle sind das Bereinigen von Excel-Exporten aus Kundensystemen, Rechnungslisten, Aufgabenlisten oder internen Reports. Die Verarbeitung erfolgt lokal, sodass sensible Geschäftsdaten nicht an externe Plattformen hochgeladen werden müssen.

---

## Possible Client Adaptations

This demo can be adapted for:

- invoice reports
- customer exports
- order lists
- task and ticket reports
- inventory files
- custom Excel templates
- recurring monthly reports
- validation reports for internal workflows

---

## Technologies Used

- Python
- pandas
- openpyxl
- pytest
- argparse
- pathlib

---

## Project Structure

```text
excel-cleanup-report-generator/
│
├── README.md
├── requirements.txt
├── .gitignore
├── LICENSE
│
├── src/
│   └── excel_cleanup_report/
│       ├── __init__.py
│       ├── __main__.py
│       ├── main.py
│       ├── loader.py
│       ├── cleaner.py
│       ├── reporter.py
│       ├── config.py
│       └── utils.py
│
├── tests/
│   ├── test_cleaner.py
│   ├── test_loader.py
│   └── test_reporter.py
│
├── examples/
│   ├── messy_invoices.csv
│   ├── messy_invoices.xlsx
│   └── output/
│
├── screenshots/
│
└── docs/
    └── use-cases.md
```

---

## Running Tests

```powershell
$env:PYTHONPATH="src"
pytest
```

Current test coverage includes:

- data cleaning logic
- amount parsing
- status normalization
- duplicate removal
- issue detection
- CSV loading
- Excel loading
- report workbook generation

---

## Portfolio Context

This project is part of a Python automation portfolio focused on practical business workflows:

- Excel/CSV automation
- data cleaning
- file processing
- report generation
- local-first office tools
- small internal software utilities

The goal is to demonstrate how Python can be used to reduce repetitive manual work in everyday office processes.

---

## License

This project is licensed under the MIT License.
