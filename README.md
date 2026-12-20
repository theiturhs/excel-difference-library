# Excel Difference Library

A lightweight Python library to compare two Excel workbooks and identify cell-level differences across worksheets with matching names.

## Overview

Comparing multiple versions of Excel reports manually can be time-consuming and error-prone, especially when working with large workbooks containing multiple worksheets.

Excel Difference Library automates this process by comparing cell values between two Excel workbooks, identifying modified cells, and generating an annotated Excel report.

The generated report highlights modified cells and displays changes in an `Old Value -> New Value` format.

## Features

- Compare two Excel workbooks.
- Identify worksheets with matching names.
- Compare cell values using their cell coordinates.
- Detect modified cell values.
- Highlight modified cells in the generated report.
- Display changes in an `Old Value -> New Value` format.
- Preserve the updated workbook as the base of the comparison report.
- Raise an error if the specified input file does not exist.

## How It Works

The library follows a simple three-step process:

1. **Read:** Extract worksheet data and cell values from both Excel workbooks.
2. **Compare:** Identify differences between corresponding cells in worksheets with matching names.
3. **Report:** Generate an annotated copy of the updated workbook with modified cells highlighted.

## Example

### Input

Two Excel workbooks:

- `old_report.xlsx` - Original workbook.
- `new_report.xlsx` - Updated workbook.

### Comparison

| Cell | Old Value | New Value |
|---|---|---|
| B2 | John | Jonathan |
| C5 | 25000 | 27500 |
| D8 | Pending | Approved |

### Generated Output

The library generates `comparison_report.xlsx`.

Modified cells are highlighted with a light-red background and display their old and new values.

Example:

```text
John -> Jonathan
25000 -> 27500
Pending -> Approved
```

## Installation

### Install from PyPI

```bash
pip install excel-difference-library
```

### Install from source

```bash
git clone https://github.com/theiturhs/excel-difference-library.git

cd excel-difference-library

pip install .
```

## Usage

```python
from excel_diff import (
    read_excel,
    compare_workbooks,
    generate_report
)

# Input Excel files
old_file = "old_report.xlsx"
new_file = "new_report.xlsx"

# Step 1: Read both workbooks
old_data = read_excel(old_file)
new_data = read_excel(new_file)

# Step 2: Compare workbook data
differences = compare_workbooks(old_data, new_data)

# Step 3: Generate comparison report
generate_report(
    new_file=new_file,
    differences=differences,
    output_path="comparison_report.xlsx"
)

print("Comparison completed successfully!")
```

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
├── pyproject.toml
├── README.md
├── LICENSE
└── .gitignore
```

## Technology Stack

- **Python** - Core implementation.
- **openpyxl** - Reading, modifying and generating Excel workbooks.
- **pytest** - Automated testing.
- **setuptools** - Python package building and distribution.

## Requirements

- Python 3.10 or later.
- openpyxl 3.1.0 or later.

## Limitations

- Comparison is performed only between worksheets with matching names.
- Cells are compared using their coordinates.
- Worksheets present in only one workbook are not included in the comparison.
- The library currently focuses on detecting modified cell values rather than structural or formatting differences.
- The generated report replaces modified cell values with their old and new values.

## Running Tests

Clone the repository and install development dependencies:

```bash
pip install ".[dev]"
```

Run the test suite:

```bash
pytest
```

## License

This project is licensed under the MIT License. See the [LICENSE](LICENSE) file for details.