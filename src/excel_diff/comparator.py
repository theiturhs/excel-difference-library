def compare_workbooks(old_data, new_data):
    """
    Compare two workbook data dictionaries.

    Returns:
        A dictionary containing differing worksheets,
        cell coordinates, and old/new values.
    """

    differences = {}

    matching_sheets = set(old_data) & set(new_data)

    for sheet_name in matching_sheets:

        old_sheet = old_data[sheet_name]
        new_sheet = new_data[sheet_name]

        sheet_differences = {}

        all_cells = set(old_sheet) | set(new_sheet)

        for coordinate in all_cells:

            old_value = old_sheet.get(coordinate)
            new_value = new_sheet.get(coordinate)

            if old_value != new_value:

                sheet_differences[coordinate] = {
                    "old_value": old_value,
                    "new_value": new_value
                }

        if sheet_differences:
            differences[sheet_name] = sheet_differences

    return differences
