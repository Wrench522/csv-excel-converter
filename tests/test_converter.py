import pandas as pd
import pytest
from pathlib import Path

from converter import convert_csv


@pytest.fixture
def sample_csv(tmp_path):
    file = tmp_path / "employees.csv"

    file.write_text(
        "Employee Name,Salary,Joining Date,Email\n"
        "John Doe,50000,2024-01-15,john@example.com\n"
        "Mary Jane,45000,2023-05-20,\n"
        "John Doe,50000,2024-01-15,john@example.com\n"
    )

    return file


def test_basic_conversion(sample_csv, tmp_path):
    output = tmp_path / "employees.xlsx"

    result = convert_csv(sample_csv, output)

    assert result.exists()

    df = pd.read_excel(result)

    assert len(df) == 3
    assert "employee_name" in df.columns


def test_duplicate_removal(sample_csv, tmp_path):
    output = tmp_path / "cleaned.xlsx"

    convert_csv(
        sample_csv,
        output,
        drop_duplicates=True
    )

    df = pd.read_excel(output)

    assert len(df) == 2


def test_column_renaming(sample_csv, tmp_path):
    output = tmp_path / "renamed.xlsx"

    convert_csv(
        sample_csv,
        output,
        rename="employee_name:full_name"
    )

    df = pd.read_excel(output)

    assert "full_name" in df.columns
    assert "employee_name" not in df.columns


def test_missing_values(sample_csv, tmp_path):
    output = tmp_path / "missing.xlsx"

    convert_csv(
        sample_csv,
        output,
        fill_missing="Not Available"
    )

    df = pd.read_excel(output)

    assert df["email"].isna().sum() == 0
    assert "Not Available" in df["email"].values


def test_missing_input(tmp_path):
    with pytest.raises(FileNotFoundError):
        convert_csv(tmp_path / "missing.csv")


def test_invalid_extension(tmp_path):
    file = tmp_path / "employees.txt"
    file.write_text("name\nJohn")

    with pytest.raises(ValueError):
        convert_csv(file)


def test_invalid_date_column(sample_csv, tmp_path):
    with pytest.raises(ValueError):
        convert_csv(
            sample_csv,
            tmp_path / "date.xlsx",
            date_columns="unknown_date"
        )


def test_excel_formatting(sample_csv, tmp_path):
    from openpyxl import load_workbook

    output = tmp_path / "formatted.xlsx"

    convert_csv(sample_csv, output)

    workbook = load_workbook(output)
    worksheet = workbook["Cleaned Data"]

    assert worksheet.freeze_panes == "A2"
    assert worksheet.auto_filter.ref is not None
    assert worksheet["A1"].font.bold is True
    assert worksheet["A1"].font.color.rgb == "00FFFFFF"


