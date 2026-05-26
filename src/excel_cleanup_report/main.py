import argparse
from pathlib import Path

from excel_cleanup_report import __version__
from excel_cleanup_report.cleaner import clean_data
from excel_cleanup_report.loader import load_input_file
from excel_cleanup_report.reporter import write_report


SUPPORTED_EXTENSIONS = {".csv", ".xlsx"}


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="excel-cleanup-report",
        description=(
            "Excel Cleanup & Report Generator - "
            "clean messy Excel/CSV business exports and generate a structured Excel report."
        ),
    )

    parser.add_argument(
        "--input",
        "-i",
        required=True,
        help="Path to the input .csv or .xlsx file.",
    )

    parser.add_argument(
        "--output",
        "-o",
        required=True,
        help="Path where the cleaned Excel report should be saved.",
    )

    parser.add_argument(
        "--version",
        action="version",
        version=f"Excel Cleanup & Report Generator {__version__}",
    )

    return parser.parse_args()


def validate_input_file(input_path: Path) -> None:
    if not input_path.exists():
        raise FileNotFoundError(f"Input file does not exist: {input_path}")

    if not input_path.is_file():
        raise ValueError(f"Input path is not a file: {input_path}")

    if input_path.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ValueError(
            "Unsupported file type. Please use a .csv or .xlsx input file."
        )


def validate_output_file(output_path: Path) -> None:
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError("Output file must be an .xlsx file.")

    output_path.parent.mkdir(parents=True, exist_ok=True)


def run(input_path: Path, output_path: Path) -> None:
    validate_input_file(input_path)
    validate_output_file(output_path)

    dataframe = load_input_file(input_path)
    result = clean_data(dataframe)

    write_report(
        output_path=output_path,
        cleaned_data=result.cleaned_data,
        issues=result.issues,
        summary=result.summary,
        input_path=input_path,
        tool_version=__version__,
    )

    print("Excel Cleanup & Report Generator")
    print("--------------------------------")
    print(f"Version: {__version__}")
    print(f"Input file:  {input_path}")
    print(f"Output file: {output_path}")
    print()
    print("Processing completed successfully.")
    print()
    print(f"Rows loaded: {result.summary['input_rows']}")
    print(f"Rows after cleaning: {result.summary['cleaned_rows']}")
    print(f"Duplicates removed: {result.summary['duplicates_removed']}")
    print(f"Rows with issues: {result.summary['rows_with_issues']}")
    print(f"Total amount: {result.summary['total_amount']:.2f}")
    print()
    print("Report created:")
    print(output_path)


def main() -> None:
    args = parse_arguments()

    input_path = Path(args.input)
    output_path = Path(args.output)

    try:
        run(input_path=input_path, output_path=output_path)
    except Exception as error:
        print(f"Error: {error}")
        raise
    