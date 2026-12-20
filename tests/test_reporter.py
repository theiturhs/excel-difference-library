from openpyxl import Workbook, load_workbook

from excel_diff.reporter import generate_report


def create_test_workbook(file_path):

    workbook = Workbook()

    worksheet = workbook.active
    worksheet.title = "Employee"

    worksheet.append(["Employee ID", "Name", "Salary"])
    worksheet.append([101, "Rahul", 50000])
    worksheet.append([102, "Priya", 60000])

    department = workbook.create_sheet("Department")

    department.append(["Dept ID", "Department"])
    department.append([1, "IT"])
    department.append([2, "HR"])

    workbook.save(file_path)
    workbook.close()


def test_generate_report_creates_file(tmp_path):

    new_file = tmp_path / "new.xlsx"
    output_file = tmp_path / "output.xlsx"

    create_test_workbook(new_file)

    differences = {
        "Employee": {
            "C2": {
                "old_value": 45000,
                "new_value": 50000
            }
        }
    }

    generate_report(new_file, differences, output_file)

    assert output_file.exists()


def test_generate_report_preserves_worksheets(tmp_path):

    new_file = tmp_path / "new.xlsx"
    output_file = tmp_path / "output.xlsx"

    create_test_workbook(new_file)

    differences = {}

    generate_report(new_file, differences, output_file)

    workbook = load_workbook(output_file)

    assert workbook.sheetnames == ["Employee", "Department"]

    workbook.close()


def test_generate_report_shows_old_and_new_values(tmp_path):

    new_file = tmp_path / "new.xlsx"
    output_file = tmp_path / "output.xlsx"

    create_test_workbook(new_file)

    differences = {
        "Employee": {
            "C2": {
                "old_value": 45000,
                "new_value": 50000
            }
        }
    }

    generate_report(new_file, differences, output_file)

    workbook = load_workbook(output_file)
    worksheet = workbook["Employee"]

    assert worksheet["C2"].value == "45000 -> 50000"

    workbook.close()


def test_generate_report_highlights_changed_cells(tmp_path):

    new_file = tmp_path / "new.xlsx"
    output_file = tmp_path / "output.xlsx"

    create_test_workbook(new_file)

    differences = {
        "Employee": {
            "C2": {
                "old_value": 45000,
                "new_value": 50000
            }
        }
    }

    generate_report(new_file, differences, output_file)

    workbook = load_workbook(output_file)
    worksheet = workbook["Employee"]

    assert worksheet["C2"].fill.fgColor.rgb == "00FFC7CE"

    workbook.close()


def test_generate_report_preserves_unchanged_cells(tmp_path):

    new_file = tmp_path / "new.xlsx"
    output_file = tmp_path / "output.xlsx"

    create_test_workbook(new_file)

    differences = {
        "Employee": {
            "C2": {
                "old_value": 45000,
                "new_value": 50000
            }
        }
    }

    generate_report(new_file, differences, output_file)

    workbook = load_workbook(output_file)
    worksheet = workbook["Employee"]

    assert worksheet["A2"].value == 101
    assert worksheet["B2"].value == "Rahul"
    assert worksheet["A3"].value == 102
    assert worksheet["B3"].value == "Priya"

    workbook.close()


def test_generate_report_does_not_modify_original_file(tmp_path):

    new_file = tmp_path / "new.xlsx"
    output_file = tmp_path / "output.xlsx"

    create_test_workbook(new_file)

    differences = {
        "Employee": {
            "C2": {
                "old_value": 45000,
                "new_value": 50000
            }
        }
    }

    generate_report(new_file, differences, output_file)

    original_workbook = load_workbook(new_file)
    original_value = original_workbook["Employee"]["C2"].value

    assert original_value == 50000

    original_workbook.close()
