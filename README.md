# CSV to Excel Converter

A Python CLI application for cleaning CSV data and exporting Excel workbooks.

## Features
- CSV to XLSX conversion
- Column normalization
- Column renaming
- Missing value handling
- Date parsing
- Duplicate removal
- Logging and error handling
- Custom input and output paths

## Technologies
- Python
- Pandas
- OpenPyXL

## Installation

pip install -r requirements.txt

## Basic Usage

python converter.py -i sample_data/employees.csv

## Advanced Usage

python converter.py \
-i sample_data/employees.csv \
-o output/cleaned_employees.xlsx \
--rename "employee_name:full_name,salary:monthly_salary" \
--date-columns "joining_date" \
--fill-missing "Not Available" \
--drop-duplicates
