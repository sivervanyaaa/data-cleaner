
# Data Cleaner — Python CSV Automation Tool

A Python tool for automated customer data cleaning, validation, and reporting.

## Features

- CSV data processing
- Duplicate removal
- Name and city normalization
- Email format validation
- Phone number formatting
- Missing value detection
- Formatted Excel reports
- CSV and TXT export
- Input error handling

## Technologies

- Python
- Pandas
- OpenPyXL

## Performance

Tested on a synthetic dataset of 10,000 records.

| Metric | Result |
|---|---:|
| Original records | 10,000 |
| Duplicates removed | 1,000 |
| Remaining records | 9,000 |
| Valid email formats | 8,100 |
| Invalid email formats | 900 |
| Missing values | 450 |
| Observed processing time | 3.27 seconds |

Processing time depends on hardware and dataset size.

## Installation

```bash
pip install -r requirements.txt
```

## Usage

```bash
python main.py
```

Enter the CSV filename when prompted.

Required columns:

- name
- email
- phone
- city

## Output Files

- cleaned_clients.csv
- invalid_clients.csv
- clients_report.xlsx
- report.txt

## Generate Test Data

```bash
python generate_test_data.py
```

## Error Handling

- Missing files
- Empty files
- Malformed CSV files
- Missing required columns

## Limitations

The tool currently requires a specific CSV column structure.
Email validation checks syntax, not mailbox existence.

## Use Cases

- Customer database cleaning
- CRM data preparation
- Spreadsheet automation
- Data quality reporting

This project uses synthetic customer data for demonstration.
