from pathlib import Path
from openpyxl import load_workbook


def read_excel(file_path):
    """
    Read an Excel workbook and extract its worksheet data.

    Args:
        file_path: Path to the Excel file.

    Returns:
        Dictionary containing worksheet names and cell values.
    """

    file_path = Path(file_path)

    if not file_path.exists():
        raise FileNotFoundError(f"Excel file not found: {file_path}")

    workbook = load_workbook(file_path, data_only=True)

    workbook_data = {}

    for worksheet in workbook.worksheets:

        sheet_data = {}

        for row in worksheet.iter_rows():
            for cell in row:

                if cell.value is not None:
                    sheet_data[cell.coordinate] = cell.value

        workbook_data[worksheet.title] = sheet_data

    workbook.close()
    return workbook_data
