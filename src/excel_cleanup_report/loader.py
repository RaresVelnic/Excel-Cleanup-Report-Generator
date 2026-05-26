from pathlib import Path

import pandas as pd


SUPPORTED_EXTENSIONS = {".csv", ".xlsx"}


def load_input_file(input_path: Path) -> pd.DataFrame:
    """
    Load a CSV or Excel file into a pandas DataFrame.

    Args:
        input_path: Path to the input file.

    Returns:
        A pandas DataFrame containing the input data.

    Raises:
        FileNotFoundError: If the input file does not exist.
        ValueError: If the file type is unsupported or the file is empty/unreadable.
    """
    input_path = Path(input_path)

    if not input_path.exists():
        raise FileNotFoundError(f"Input file does not exist: {input_path}")

    if not input_path.is_file():
        raise ValueError(f"Input path is not a file: {input_path}")

    file_extension = input_path.suffix.lower()

    if file_extension not in SUPPORTED_EXTENSIONS:
        raise ValueError("Unsupported file type. Please use a .csv or .xlsx file.")

    try:
        if file_extension == ".csv":
            dataframe = pd.read_csv(input_path)

        elif file_extension == ".xlsx":
            dataframe = pd.read_excel(input_path)

        else:
            raise ValueError("Unsupported file type. Please use a .csv or .xlsx file.")

    except pd.errors.EmptyDataError as error:
        raise ValueError(f"Input file is empty: {input_path}") from error

    except Exception as error:
        raise ValueError(f"Could not read input file: {input_path}") from error

    if dataframe.empty:
        raise ValueError(f"Input file contains no data rows: {input_path}")

    return dataframe