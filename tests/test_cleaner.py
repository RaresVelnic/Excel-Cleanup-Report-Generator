import pandas as pd

from excel_cleanup_report.cleaner import (
    clean_data,
    normalize_column_key,
    normalize_status_value,
    parse_amount,
)


def test_normalize_column_key():
    assert normalize_column_key(" Customer Name ") == "customer name"
    assert normalize_column_key("Invoice_Date") == "invoice date"
    assert normalize_column_key("Invoice-Date") == "invoice date"


def test_normalize_status_value():
    assert normalize_status_value("paid") == "paid"
    assert normalize_status_value("Paid") == "paid"
    assert normalize_status_value("bezahlt") == "paid"

    assert normalize_status_value("open") == "open"
    assert normalize_status_value("Offen") == "open"
    assert normalize_status_value("pending") == "open"

    assert normalize_status_value("overdue") == "overdue"
    assert normalize_status_value("überfällig") == "overdue"
    assert normalize_status_value("late") == "overdue"

    assert normalize_status_value("something else") == "unknown"
    assert normalize_status_value(None) == "unknown"


def test_parse_amount_german_format():
    assert parse_amount("1.200,50 €") == 1200.50
    assert parse_amount("2.500,00 €") == 2500.00
    assert parse_amount("999,90 €") == 999.90


def test_parse_amount_english_format():
    assert parse_amount("1,200.50") == 1200.50
    assert parse_amount("1200.50") == 1200.50


def test_parse_amount_invalid_value():
    assert pd.isna(parse_amount("abc"))
    assert pd.isna(parse_amount(""))
    assert pd.isna(parse_amount(None))


def test_clean_data_removes_duplicates():
    dataframe = pd.DataFrame(
        [
            {
                "Customer": "Müller GmbH",
                "Invoice Date": "01.05.2026",
                "Amount": "1.200,50 €",
                "Status": "bezahlt",
                "Department": "Sales",
                "Invoice ID": "INV-1001",
            },
            {
                "Customer": "Müller GmbH",
                "Invoice Date": "01.05.2026",
                "Amount": "1.200,50 €",
                "Status": "bezahlt",
                "Department": "Sales",
                "Invoice ID": "INV-1001",
            },
        ]
    )

    result = clean_data(dataframe)

    assert result.summary["input_rows"] == 2
    assert result.summary["cleaned_rows"] == 1
    assert result.summary["duplicates_removed"] == 1


def test_clean_data_normalizes_columns_and_values():
    dataframe = pd.DataFrame(
        [
            {
                "Customer": "  Weber Consulting  ",
                "Invoice Date": "5/3/26",
                "Amount": "1,450.75",
                "Status": "OPEN",
                "Department": "Operations",
                "Invoice ID": "INV-1003",
            }
        ]
    )

    result = clean_data(dataframe)
    cleaned = result.cleaned_data.iloc[0]

    assert cleaned["customer_name"] == "Weber Consulting"
    assert cleaned["amount"] == 1450.75
    assert cleaned["status"] == "open"
    assert cleaned["department"] == "Operations"
    assert result.summary["rows_with_issues"] == 0


def test_clean_data_detects_issues():
    dataframe = pd.DataFrame(
        [
            {
                "Customer": "",
                "Invoice Date": "invalid-date",
                "Amount": "-150.00",
                "Status": "unknownstatus",
                "Department": "Marketing",
                "Invoice ID": "",
            }
        ]
    )

    result = clean_data(dataframe)

    assert result.summary["rows_with_issues"] == 1

    issue_types = set(result.issues["issue_type"].tolist())

    assert "missing_invoice_id" in issue_types
    assert "missing_customer_name" in issue_types
    assert "invalid_invoice_date" in issue_types
    assert "suspicious_amount" in issue_types
    assert "unknown_status" in issue_types