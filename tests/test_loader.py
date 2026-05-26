import pandas as pd
import pytest

from excel_cleanup_report.loader import load_input_file


def test_load_csv_file(tmp_path):
    input_file = tmp_path / "sample.csv"
    input_file.write_text(
        "Customer,Amount\nMüller GmbH,1200.50\n",
        encoding="utf-8",
    )

    dataframe = load_input_file(input_file)

    assert len(dataframe) == 1
    assert list(dataframe.columns) == ["Customer", "Amount"]
    assert dataframe.iloc[0]["Customer"] == "Müller GmbH"


def test_load_xlsx_file(tmp_path):
    input_file = tmp_path / "sample.xlsx"

    dataframe = pd.DataFrame(
        [
            {
                "Customer": "Müller GmbH",
                "Amount": 1200.50,
            }
        ]
    )
    dataframe.to_excel(input_file, index=False)

    loaded_dataframe = load_input_file(input_file)

    assert len(loaded_dataframe) == 1
    assert list(loaded_dataframe.columns) == ["Customer", "Amount"]
    assert loaded_dataframe.iloc[0]["Customer"] == "Müller GmbH"


def test_load_unsupported_file_type(tmp_path):
    input_file = tmp_path / "sample.txt"
    input_file.write_text("not a spreadsheet", encoding="utf-8")

    with pytest.raises(ValueError, match="Unsupported file type"):
        load_input_file(input_file)


def test_load_missing_file(tmp_path):
    input_file = tmp_path / "missing.csv"

    with pytest.raises(FileNotFoundError):
        load_input_file(input_file)