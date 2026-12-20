from pathlib import Path

from excel_diff.reader import read_excel
from excel_diff.comparator import compare_workbooks
from excel_diff.reporter import generate_report

old_file = Path("sample_files/old_report.xlsx")
new_file = Path("sample_files/new_report.xlsx")
output_file = Path("sample_files/difference_report.xlsx")


old_data = read_excel(old_file)
new_data = read_excel(new_file)


differences = compare_workbooks(old_data, new_data)

generate_report(
    new_file,
    differences,
    output_file
)


print("Comparison completed!")
print(f"Report generated at: {output_file}")

for sheet_name, sheet_differences in differences.items():

    print(f"\nWorksheet: {sheet_name}")

    for cell, values in sheet_differences.items():

        print(
            f"{cell}: "
            f"{values['old_value']} -> {values['new_value']}"
        )
