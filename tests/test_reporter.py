import pandas as pd
from openpyxl import load_workbook

from excel_cleanup_report.reporter import write_report


def test_write_report_creates_expected_workbook(tmp_path):
    output_file = tmp_path / "cleaned_report.xlsx"
    input_file = tmp_path / "messy_invoices.csv"

    cleaned_data = pd.DataFrame(
        [
            {
                "invoice_id": "INV-1001",
                "customer_name": "Müller GmbH",
                "invoice_date": "2026-05-01",
                "amount": 1200.50,
                "status": "paid",
                "department": "Sales",
            }
        ]
    )

    issues = pd.DataFrame(
        columns=[
            "original_row_number",
            "issue_type",
            "issue_details",
            "invoice_id",
            "customer_name",
            "invoice_date",
            "amount",
            "status",
            "department",
        ]
    )

    summary = {
        "input_rows": 1,
        "cleaned_rows": 1,
        "duplicates_removed": 0,
        "rows_with_issues": 0,
        "total_amount": 1200.50,
        "count_by_status": {"paid": 1},
        "count_by_department": {"Sales": 1},
    }

    write_report(
        output_path=output_file,
        cleaned_data=cleaned_data,
        issues=issues,
        summary=summary,
        input_path=input_file,
        tool_version="1.0.0",
    )

    assert output_file.exists()

    workbook = load_workbook(output_file)

    assert "Cleaned Data" in workbook.sheetnames
    assert "Summary" in workbook.sheetnames
    assert "Issues Found" in workbook.sheetnames
    assert "Metadata" in workbook.sheetnames


def test_write_report_adds_cleaned_data(tmp_path):
    output_file = tmp_path / "cleaned_report.xlsx"
    input_file = tmp_path / "messy_invoices.csv"

    cleaned_data = pd.DataFrame(
        [
            {
                "invoice_id": "INV-1001",
                "customer_name": "Müller GmbH",
                "invoice_date": "2026-05-01",
                "amount": 1200.50,
                "status": "paid",
                "department": "Sales",
            }
        ]
    )

    issues = pd.DataFrame()
    summary = {
        "input_rows": 1,
        "cleaned_rows": 1,
        "duplicates_removed": 0,
        "rows_with_issues": 0,
        "total_amount": 1200.50,
        "count_by_status": {"paid": 1},
        "count_by_department": {"Sales": 1},
    }

    write_report(
        output_path=output_file,
        cleaned_data=cleaned_data,
        issues=issues,
        summary=summary,
        input_path=input_file,
        tool_version="1.0.0",
    )

    workbook = load_workbook(output_file)
    worksheet = workbook["Cleaned Data"]

    assert worksheet["A1"].value == "invoice_id"
    assert worksheet["A2"].value == "INV-1001"
    assert worksheet["B2"].value == "Müller GmbH"