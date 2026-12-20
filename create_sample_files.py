from openpyxl import Workbook
from pathlib import Path

folder = Path("sample_files")
folder.mkdir(exist_ok=True)


def create_workbook(file_path, employee_data, department_data):

    workbook = Workbook()

    employee = workbook.active
    employee.title = "Employee"

    for row in employee_data:
        employee.append(row)

    department = workbook.create_sheet("Department")

    for row in department_data:
        department.append(row)

    workbook.save(file_path)
    workbook.close()


old_employee = [
    ["Employee ID", "Name", "Salary", "Department"],
    [101, "Rahul", 50000, "IT"],
    [102, "Priya", 60000, "HR"],
    [103, "Amit", 55000, "Finance"]
]

old_department = [
    ["Dept ID", "Department", "Location"],
    [1, "IT", "Pune"],
    [2, "HR", "Mumbai"],
    [3, "Finance", "Bangalore"]
]


new_employee = [
    ["Employee ID", "Name", "Salary", "Department"],
    [101, "Rahul", 55000, "IT"],
    [102, "Priya", 60000, "Operations"],
    [103, "Amit", 58000, "Finance"]
]

new_department = [
    ["Dept ID", "Department", "Location"],
    [1, "IT", "Pune"],
    [2, "HR", "Hyderabad"],
    [3, "Finance", "Bangalore"]
]


create_workbook(
    folder / "old_report.xlsx",
    old_employee,
    old_department
)

create_workbook(
    folder / "new_report.xlsx",
    new_employee,
    new_department
)

print("Sample Excel files created successfully!")