import pytest
from openpyxl import Workbook

from excel_diff.reader import read_excel


def create_sample_workbook(file_path):
    """Create a sample Excel workbook for testing."""

    workbook = Workbook()

    worksheet = workbook.active
    worksheet.title = "Employees"

    worksheet["A1"] = "ID"
    worksheet["B1"] = "Name"

    worksheet["A2"] = 101
    worksheet["B2"] = "Rahul"

    workbook.create_sheet("Salary")

    workbook.save(file_path)
    workbook.close()


def test_read_excel_successfully(tmp_path):
    file_path = tmp_path / "sample.xlsx"

    create_sample_workbook(file_path)

    result = read_excel(file_path)

    assert "Employees" in result
    assert "Salary" in result

    assert result["Employees"]["A1"] == "ID"
    assert result["Employees"]["B2"] == "Rahul"
    assert result["Employees"]["A2"] == 101


def test_read_excel_with_missing_file(tmp_path):
    file_path = tmp_path / "missing.xlsx"

    with pytest.raises(FileNotFoundError):
        read_excel(file_path)


def test_read_excel_with_empty_sheet(tmp_path):
    file_path = tmp_path / "empty.xlsx"

    workbook = Workbook()
    workbook.active.title = "Empty"

    workbook.save(file_path)
    workbook.close()

    result = read_excel(file_path)

    assert result == {"Empty": {}}
