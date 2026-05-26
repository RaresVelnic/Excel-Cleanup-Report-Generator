from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def write_report(
    output_path: Path,
    cleaned_data: pd.DataFrame,
    issues: pd.DataFrame,
    summary: dict,
    input_path: Path,
    tool_version: str,
) -> None:
    """
    Write the cleaned data, summary, issues, and metadata into an Excel workbook.
    """
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    summary_tables = build_summary_tables(summary)
    metadata = build_metadata_table(
        input_path=input_path,
        output_path=output_path,
        tool_version=tool_version,
        summary=summary,
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        cleaned_data.to_excel(writer, sheet_name="Cleaned Data", index=False)
        summary_tables["general"].to_excel(
            writer,
            sheet_name="Summary",
            index=False,
            startrow=0,
        )
        summary_tables["status"].to_excel(
            writer,
            sheet_name="Summary",
            index=False,
            startrow=len(summary_tables["general"]) + 3,
        )
        summary_tables["department"].to_excel(
            writer,
            sheet_name="Summary",
            index=False,
            startrow=len(summary_tables["general"]) + len(summary_tables["status"]) + 6,
        )
        issues.to_excel(writer, sheet_name="Issues Found", index=False)
        metadata.to_excel(writer, sheet_name="Metadata", index=False)

    format_workbook(output_path)


def build_summary_tables(summary: dict) -> dict[str, pd.DataFrame]:
    """
    Convert the summary dictionary into small DataFrames for Excel output.
    """
    general = pd.DataFrame(
        [
            {"Metric": "Input rows", "Value": summary.get("input_rows", 0)},
            {"Metric": "Rows after cleaning", "Value": summary.get("cleaned_rows", 0)},
            {"Metric": "Duplicates removed", "Value": summary.get("duplicates_removed", 0)},
            {"Metric": "Rows with issues", "Value": summary.get("rows_with_issues", 0)},
            {"Metric": "Total amount", "Value": round(summary.get("total_amount", 0), 2)},
        ]
    )

    status = pd.DataFrame(
        [
            {"Status": status, "Count": count}
            for status, count in summary.get("count_by_status", {}).items()
        ]
    )

    department = pd.DataFrame(
        [
            {"Department": department, "Count": count}
            for department, count in summary.get("count_by_department", {}).items()
        ]
    )

    return {
        "general": general,
        "status": status,
        "department": department,
    }


def build_metadata_table(
    input_path: Path,
    output_path: Path,
    tool_version: str,
    summary: dict,
) -> pd.DataFrame:
    """
    Build metadata table for traceability.
    """
    return pd.DataFrame(
        [
            {"Field": "Input file", "Value": str(input_path)},
            {"Field": "Output file", "Value": str(output_path)},
            {"Field": "Processed at", "Value": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
            {"Field": "Tool version", "Value": tool_version},
            {"Field": "Rows before cleaning", "Value": summary.get("input_rows", 0)},
            {"Field": "Rows after cleaning", "Value": summary.get("cleaned_rows", 0)},
            {"Field": "Duplicates removed", "Value": summary.get("duplicates_removed", 0)},
            {"Field": "Issues found", "Value": summary.get("rows_with_issues", 0)},
        ]
    )


def format_workbook(output_path: Path) -> None:
    """
    Apply simple Excel formatting to all sheets.
    """
    from openpyxl import load_workbook

    workbook = load_workbook(output_path)

    for worksheet in workbook.worksheets:
        freeze_top_row(worksheet)
        format_header_row(worksheet)
        adjust_column_widths(worksheet)
        add_autofilter(worksheet)

    workbook.save(output_path)


def freeze_top_row(worksheet) -> None:
    worksheet.freeze_panes = "A2"


def format_header_row(worksheet) -> None:
    for cell in worksheet[1]:
        cell.font = Font(bold=True)


def adjust_column_widths(worksheet) -> None:
    for column_cells in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)

        for cell in column_cells:
            cell_value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(cell_value))

        adjusted_width = min(max_length + 2, 40)
        worksheet.column_dimensions[column_letter].width = adjusted_width


def add_autofilter(worksheet) -> None:
    if worksheet.max_row > 1 and worksheet.max_column > 1:
        worksheet.auto_filter.ref = worksheet.dimensions
        