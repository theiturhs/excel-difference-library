
from excel_diff.comparator import compare_workbooks


def test_compare_workbooks_with_differences():
    """Verify that changed cell values are identified."""

    old_data = {
        "Employees": {
            "A1": "ID",
            "B1": "Rahul",
            "C1": 50000
        }
    }

    new_data = {
        "Employees": {
            "A1": "ID",
            "B1": "Rahul",
            "C1": 55000
        }
    }

    result = compare_workbooks(old_data, new_data)

    assert result == {
        "Employees": {
            "C1": {
                "old_value": 50000,
                "new_value": 55000
            }
        }
    }


def test_compare_workbooks_with_no_differences():
    """Verify that identical workbooks return an empty dictionary."""

    old_data = {
        "Employees": {
            "A1": "ID",
            "B1": "Rahul"
        }
    }

    new_data = {
        "Employees": {
            "A1": "ID",
            "B1": "Rahul"
        }
    }

    result = compare_workbooks(old_data, new_data)

    assert result == {}


def test_compare_workbooks_with_missing_cell():
    """Verify that missing cells are identified as differences."""

    old_data = {
        "Employees": {
            "A1": "ID",
            "B1": "Rahul",
            "C1": 50000
        }
    }

    new_data = {
        "Employees": {
            "A1": "ID",
            "B1": "Rahul"
        }
    }

    result = compare_workbooks(old_data, new_data)

    assert result == {
        "Employees": {
            "C1": {
                "old_value": 50000,
                "new_value": None
            }
        }
    }


def test_compare_only_matching_worksheets():
    """Verify that worksheets without matching names are ignored."""

    old_data = {
        "Employees": {
            "A1": "Rahul"
        },
        "Salary": {
            "A1": 50000
        }
    }

    new_data = {
        "Employees": {
            "A1": "Rahul"
        },
        "Departments": {
            "A1": "Finance"
        }
    }

    result = compare_workbooks(old_data, new_data)

    assert result == {}


def test_compare_multiple_worksheets():
    """Verify that differences across multiple worksheets are identified."""

    old_data = {
        "Employees": {
            "A1": "Rahul",
            "B1": 50000
        },
        "Departments": {
            "A1": "Finance"
        }
    }

    new_data = {
        "Employees": {
            "A1": "Rahul",
            "B1": 55000
        },
        "Departments": {
            "A1": "Technology"
        }
    }

    result = compare_workbooks(old_data, new_data)

    assert result == {
        "Employees": {
            "B1": {
                "old_value": 50000,
                "new_value": 55000
            }
        },
        "Departments": {
            "A1": {
                "old_value": "Finance",
                "new_value": "Technology"
            }
        }
    }
