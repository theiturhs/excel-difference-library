from openpyxl import load_workbook
from openpyxl.styles import PatternFill


def generate_report(new_file, differences, output_path):
    """
    Generate an annotated copy of the new Excel workbook.

    Changed cells display:
        old_value -> new_value

    Changed cells are highlighted.
    All other workbook content is preserved.
    """

    workbook = load_workbook(new_file)

    difference_fill = PatternFill(
        start_color="FFC7CE",
        end_color="FFC7CE",
        fill_type="solid"
    )

    for sheet_name, sheet_differences in differences.items():

        worksheet = workbook[sheet_name]

        for coordinate, values in sheet_differences.items():

            old_value = values["old_value"]
            new_value = values["new_value"]

            cell = worksheet[coordinate]

            cell.value = f"{old_value} -> {new_value}"

            cell.fill = difference_fill

    workbook.save(output_path)
    workbook.close()
