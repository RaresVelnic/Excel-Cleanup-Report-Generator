import re
from dataclasses import dataclass

import pandas as pd

from excel_cleanup_report.config import COLUMN_ALIASES, STANDARD_COLUMNS, STATUS_ALIASES


@dataclass
class CleaningResult:
    cleaned_data: pd.DataFrame
    issues: pd.DataFrame
    summary: dict


def normalize_column_key(column_name: str) -> str:
    """
    Normalize a raw column name so it can be matched against known aliases.
    """
    normalized = str(column_name).strip().lower()
    normalized = normalized.replace("_", " ")
    normalized = normalized.replace("-", " ")
    normalized = re.sub(r"\s+", " ", normalized)
    return normalized


def normalize_columns(dataframe: pd.DataFrame) -> pd.DataFrame:
    """
    Rename messy input columns to standard project column names.
    """
    dataframe = dataframe.copy()

    rename_map = {}
    for column in dataframe.columns:
        normalized_key = normalize_column_key(column)
        if normalized_key in COLUMN_ALIASES:
            rename_map[column] = COLUMN_ALIASES[normalized_key]
        else:
            rename_map[column] = normalized_key.replace(" ", "_")

    dataframe = dataframe.rename(columns=rename_map)

    return dataframe


def remove_empty_rows(dataframe: pd.DataFrame) -> pd.DataFrame:
    """
    Remove rows that are completely empty.
    """
    return dataframe.dropna(how="all").copy()


def trim_text_fields(dataframe: pd.DataFrame) -> pd.DataFrame:
    """
    Trim whitespace from all string values in the DataFrame.
    """
    dataframe = dataframe.copy()

    for column in dataframe.columns:
        dataframe[column] = dataframe[column].map(
            lambda value: value.strip() if isinstance(value, str) else value
        )

    return dataframe


def normalize_status_value(value) -> str:
    """
    Normalize status values to paid/open/overdue/unknown.
    """
    if pd.isna(value):
        return "unknown"

    normalized = str(value).strip().lower()
    normalized = normalized.replace("ä", "ae")
    normalized = normalized.replace("ö", "oe")
    normalized = normalized.replace("ü", "ue")
    normalized = normalized.replace("ß", "ss")
    normalized = re.sub(r"\s+", " ", normalized)

    return STATUS_ALIASES.get(normalized, "unknown")


def normalize_status_column(dataframe: pd.DataFrame) -> pd.DataFrame:
    dataframe = dataframe.copy()

    if "status" in dataframe.columns:
        dataframe["status"] = dataframe["status"].map(normalize_status_value)

    return dataframe


def parse_amount(value):
    """
    Parse messy amount formats into float values.

    Supported examples:
    - 1.200,50 €
    - 1200.50
    - 1,200.50
    - 1200,50
    - € 1.200,50
    """
    if pd.isna(value):
        return pd.NA

    if isinstance(value, int | float):
        return float(value)

    text = str(value).strip()

    if not text:
        return pd.NA

    text = text.replace("€", "")
    text = text.replace("EUR", "")
    text = text.replace("eur", "")
    text = text.replace('"', "")
    text = text.replace("'", "")
    text = text.replace(" ", "")

    has_comma = "," in text
    has_dot = "." in text

    if has_comma and has_dot:
        last_comma = text.rfind(",")
        last_dot = text.rfind(".")

        if last_comma > last_dot:
            # German format: 1.200,50
            text = text.replace(".", "")
            text = text.replace(",", ".")
        else:
            # English format: 1,200.50
            text = text.replace(",", "")

    elif has_comma:
        # Assume comma is decimal separator.
        text = text.replace(",", ".")

    try:
        return float(text)
    except ValueError:
        return pd.NA


def normalize_amount_column(dataframe: pd.DataFrame) -> pd.DataFrame:
    dataframe = dataframe.copy()

    if "amount" in dataframe.columns:
        dataframe["amount"] = dataframe["amount"].map(parse_amount)

    return dataframe


def normalize_date_column(dataframe: pd.DataFrame) -> pd.DataFrame:
    dataframe = dataframe.copy()

    if "invoice_date" in dataframe.columns:
        parsed_dates = pd.to_datetime(
            dataframe["invoice_date"],
            errors="coerce",
            dayfirst=True,
        )

        dataframe["invoice_date"] = parsed_dates.dt.strftime("%Y-%m-%d")
        dataframe.loc[parsed_dates.isna(), "invoice_date"] = pd.NA

    return dataframe


def add_missing_standard_columns(dataframe: pd.DataFrame) -> pd.DataFrame:
    dataframe = dataframe.copy()

    for column in STANDARD_COLUMNS:
        if column not in dataframe.columns:
            dataframe[column] = pd.NA

    return dataframe


def detect_issues(dataframe: pd.DataFrame) -> pd.DataFrame:
    """
    Detect missing or suspicious values in cleaned data.
    """
    issue_rows = []

    for row_position, (_, row) in enumerate(dataframe.iterrows(), start=2):
        # row_position starts at 2 because Excel row 1 is usually the header.

        if pd.isna(row.get("invoice_id")) or str(row.get("invoice_id")).strip() == "":
            issue_rows.append(
                _build_issue(
                    row_position,
                    "missing_invoice_id",
                    "Invoice ID is missing.",
                    row,
                )
            )

        if pd.isna(row.get("customer_name")) or str(row.get("customer_name")).strip() == "":
            issue_rows.append(
                _build_issue(
                    row_position,
                    "missing_customer_name",
                    "Customer name is missing.",
                    row,
                )
            )

        if pd.isna(row.get("invoice_date")) or str(row.get("invoice_date")).strip() == "":
            issue_rows.append(
                _build_issue(
                    row_position,
                    "invalid_invoice_date",
                    "Invoice date is missing or invalid.",
                    row,
                )
            )

        amount = row.get("amount")
        if pd.isna(amount):
            issue_rows.append(
                _build_issue(
                    row_position,
                    "invalid_amount",
                    "Amount is missing or invalid.",
                    row,
                )
            )
        elif amount <= 0:
            issue_rows.append(
                _build_issue(
                    row_position,
                    "suspicious_amount",
                    "Amount is zero or negative.",
                    row,
                )
            )

        if row.get("status") == "unknown":
            issue_rows.append(
                _build_issue(
                    row_position,
                    "unknown_status",
                    "Status could not be normalized.",
                    row,
                )
            )

    return pd.DataFrame(issue_rows)


def _build_issue(row_number: int, issue_type: str, issue_details: str, row: pd.Series) -> dict:
    return {
        "original_row_number": row_number,
        "issue_type": issue_type,
        "issue_details": issue_details,
        "invoice_id": row.get("invoice_id"),
        "customer_name": row.get("customer_name"),
        "invoice_date": row.get("invoice_date"),
        "amount": row.get("amount"),
        "status": row.get("status"),
        "department": row.get("department"),
    }


def create_summary(
    input_rows: int,
    cleaned_data: pd.DataFrame,
    issues: pd.DataFrame,
    duplicates_removed: int,
) -> dict:
    return {
        "input_rows": input_rows,
        "cleaned_rows": len(cleaned_data),
        "duplicates_removed": duplicates_removed,
        "rows_with_issues": issues["original_row_number"].nunique() if not issues.empty else 0,
        "total_amount": cleaned_data["amount"].sum(skipna=True) if "amount" in cleaned_data.columns else 0,
        "count_by_status": (
            cleaned_data["status"].value_counts(dropna=False).to_dict()
            if "status" in cleaned_data.columns
            else {}
        ),
        "count_by_department": (
            cleaned_data["department"].value_counts(dropna=False).to_dict()
            if "department" in cleaned_data.columns
            else {}
        ),
    }


def clean_data(dataframe: pd.DataFrame) -> CleaningResult:
    """
    Run the full cleaning pipeline.
    """
    input_rows = len(dataframe)

    cleaned = (
        dataframe
        .pipe(remove_empty_rows)
        .pipe(normalize_columns)
        .pipe(add_missing_standard_columns)
        .pipe(trim_text_fields)
        .pipe(normalize_status_column)
        .pipe(normalize_amount_column)
        .pipe(normalize_date_column)
    )

    rows_before_duplicates = len(cleaned)
    cleaned = cleaned.drop_duplicates().copy()
    duplicates_removed = rows_before_duplicates - len(cleaned)

    # Keep standard columns first, then any additional columns.
    ordered_columns = [
        column for column in STANDARD_COLUMNS if column in cleaned.columns
    ] + [
        column for column in cleaned.columns if column not in STANDARD_COLUMNS
    ]

    cleaned = cleaned[ordered_columns]

    issues = detect_issues(cleaned)
    summary = create_summary(
        input_rows=input_rows,
        cleaned_data=cleaned,
        issues=issues,
        duplicates_removed=duplicates_removed,
    )

    return CleaningResult(
        cleaned_data=cleaned,
        issues=issues,
        summary=summary,
    )