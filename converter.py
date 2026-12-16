import argparse
import logging
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

# Logging configuration
Path("logs").mkdir(exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler("logs/converter.log"),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)


def normalize_column(name):
    name = str(name).strip().lower()
    name = re.sub(r"[^\w]+", "_", name)
    return name.strip("_")


def convert_csv(input_file, output_file=None,
                rename=None, date_columns=None,
                fill_missing=None, drop_duplicates=False):

    source = Path(input_file)

    if not source.exists() or not source.is_file():
        raise FileNotFoundError(f"Input file not found: {source}")

    if source.suffix.lower() != ".csv":
        raise ValueError("Input file must have a .csv extension.")

    destination = Path(output_file) if output_file else source.with_suffix(".xlsx")

    if destination.suffix.lower() != ".xlsx":
        raise ValueError("Output file must have an .xlsx extension.")

    if source.resolve() == destination.resolve():
        raise ValueError("Input and output files must be different.")

    destination.parent.mkdir(parents=True, exist_ok=True)

    logger.info("Reading CSV: %s", source)

    df = pd.read_csv(source, encoding="utf-8-sig", skipinitialspace=True)

    if len(df.columns) == 0:
        raise ValueError("CSV contains no columns.")

    logger.info("Loaded %d rows and %d columns", len(df), len(df.columns))

    # Normalize column names
    df.columns = [normalize_column(c) for c in df.columns]

    if not df.columns.is_unique:
        raise ValueError("Duplicate columns after normalization.")

    # Clean text
    for column in df.select_dtypes(include=["object", "string"]).columns:
        df[column] = df[column].map(
            lambda value: value.strip() if isinstance(value, str) else value
        )

    # Standardize missing values
    df = df.replace(
        ["", "N/A", "n/a", "NA", "null", "NULL", "None"],
        pd.NA
    )

    logger.info("Missing values: %d", df.isna().sum().sum())

    # Rename columns
    if rename:
        mapping = {}

        for item in rename.split(","):
            if ":" not in item:
                raise ValueError("Use rename format old:new")

            old, new = item.split(":", 1)
            mapping[normalize_column(old)] = normalize_column(new)

        missing = set(mapping) - set(df.columns)

        if missing:
            raise ValueError(f"Rename columns not found: {missing}")

        df = df.rename(columns=mapping)

        if not df.columns.is_unique:
            raise ValueError("Column renaming created duplicate columns.")

        logger.info("Columns renamed successfully.")

    # Parse dates
    if date_columns:
        for column in date_columns.split(","):
            column = normalize_column(column)

            if column not in df.columns:
                raise ValueError(f"Date column not found: {column}")

            original = df[column]
            parsed = pd.to_datetime(original, errors="coerce")

            invalid = (original.notna() & parsed.isna()).sum()

            if invalid:
                logger.warning("%d invalid dates in %s", invalid, column)

            df[column] = parsed

            logger.info("Parsed date column: %s", column)

    # Fill missing values
    if fill_missing is not None:
        for column in df.columns:
            if pd.api.types.is_datetime64_any_dtype(df[column]):
                continue

            df[column] = df[column].fillna(fill_missing)

        logger.info("Missing values replaced in non-date columns.")

    # Remove duplicates
    if drop_duplicates:
        before = len(df)
        df = df.drop_duplicates()
        logger.info("Removed %d duplicate rows", before - len(df))

    # Export Excel
    df.to_excel(
        destination,
        index=False,
        engine="openpyxl",
        sheet_name="Cleaned Data"
    )

    # Professional Excel formatting
    from openpyxl import load_workbook

    workbook = load_workbook(destination)
    worksheet = workbook["Cleaned Data"]

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="17365D"
    )

    header_font = Font(
        bold=True,
        color="FFFFFF",
        size=11
    )

    alternate_fill = PatternFill(
        fill_type="solid",
        fgColor="EAF2F8"
    )

    thin_border = Border(
        bottom=Side(style="thin", color="D9E2F3")
    )

    # Format headers
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border

    # Alternate row colors
    for row in range(2, worksheet.max_row + 1):
        for cell in worksheet[row]:
            if row % 2 == 0:
                cell.fill = alternate_fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center")

    # Automatic column widths
    for column_cells in worksheet.columns:
        column_letter = column_cells[0].column_letter
        max_length = max(
            len(str(cell.value)) if cell.value is not None else 0
            for cell in column_cells
        )
        worksheet.column_dimensions[column_letter].width = min(
            max(max_length + 4, 12), 40
        )

    # Freeze header and enable filters
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    # Format date and numeric columns
    for column_cells in worksheet.columns:
        header = str(column_cells[0].value).lower()

        for cell in column_cells[1:]:
            if "date" in header and cell.value is not None:
                cell.number_format = "yyyy-mm-dd"

            if any(word in header for word in ("salary", "amount", "price")):
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.00'

    workbook.save(destination)

    logger.info("Professional Excel formatting applied.")
    logger.info("Conversion successful: %s", destination)
    logger.info("Final rows: %d", len(df))

    return destination


def main():
    parser = argparse.ArgumentParser(
        description="CSV to Excel Converter"
    )

    parser.add_argument("-i", "--input", required=True)
    parser.add_argument("-o", "--output")
    parser.add_argument("--rename")
    parser.add_argument("--date-columns")
    parser.add_argument("--fill-missing")
    parser.add_argument("--drop-duplicates", action="store_true")

    args = parser.parse_args()

    try:
        convert_csv(
            args.input,
            args.output,
            args.rename,
            args.date_columns,
            args.fill_missing,
            args.drop_duplicates
        )

    except (
        FileNotFoundError,
        ValueError,
        pd.errors.ParserError,
        UnicodeError,
        OSError
    ) as error:
        logger.error("Conversion failed: %s", error)
        sys.exit(1)

    except Exception:
        logger.exception("Unexpected error occurred.")
        sys.exit(1)


if __name__ == "__main__":
    main()
