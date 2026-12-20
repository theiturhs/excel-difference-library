# Excel Difference Library

A lightweight Python library for comparing Excel workbooks and identifying changes between cells across worksheets with matching names.

## Overview

Comparing two versions of an Excel report manually can be tedious and error-prone, particularly when workbooks contain multiple worksheets and large datasets.

**Excel Difference Library** automates this process by comparing cell values between two Excel workbooks, identifying modified cells, and generating an Excel report that clearly displays the differences.

## Features

- Compare two Excel workbooks.
- Identify worksheets with matching names.
- Detect cells with modified values.
- Highlight cells containing differences in the comparison report.
- Display changes in an `Old Value → New Value` format.
- Generate an Excel report for easy review.

## How It Works

1. Provide the original Excel workbook.
2. Provide the updated Excel workbook.
3. The library compares worksheets with matching names.
4. Modified cell values are identified.
5. A comparison report is generated with highlighted differences.

## Example

**Input files:**

- `old_report.xlsx` — Original workbook.
- `new_report.xlsx` — Updated workbook.

**Example comparison:**

| Cell | Old Value | New Value |
|---|---|---|
| B2 | John | Jonathan |
| C5 | 25000 | 27500 |
| D8 | Pending | Approved |

The generated report highlights the modified cells and displays their old and new values.

## Project Structure

```text
excel-difference-library/
│
├── sample_files/
│   ├── old_report.xlsx
│   └── new_report.xlsx
│
├── src/
│   └── excel_diff/
│       ├── __init__.py
│       ├── comparator.py
│       ├── reader.py
│       └── reporter.py
│
├── tests/
│   ├── test_comparator.py
│   ├── test_reader.py
│   └── test_reporter.py
│
├── LICENSE
└── README.md
```

## Technology Stack
- Python – Core implementation.
- openpyxl – Excel workbook reading, writing, and formatting.
- pytest – Automated testing.

## Installation
Installation instructions coming soon.

## Usage
Usage examples coming soon.

## Requirements
- Python 3.10 or later.
- openpyxl.

## Future Enhancements
- Configurable comparison options.
- Improved reporting and customization.
- Support for larger workbooks.

## License
Distributed under the MIT License. See LICENSE for more information.