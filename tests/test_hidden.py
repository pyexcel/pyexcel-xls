import os

import pytest
import xlwt

from pyexcel_xls import get_data


def test_simple_hidden_sheets():
    data = get_data(
        os.path.join("tests", "fixtures", "hidden.xls"),
        skip_hidden_row_and_column=True,
    )
    expected = [[1, 3], [7, 9]]
    assert data["Sheet1"] == expected


def test_complex_hidden_sheets():
    data = get_data(
        os.path.join("tests", "fixtures", "complex_hidden_sheets.xls"),
        skip_hidden_row_and_column=True,
    )
    expected = [[1, 3, 5, 7, 9], [31, 33, 35, 37, 39], [61, 63, 65, 67]]
    assert data["Sheet1"] == expected


@pytest.mark.parametrize("axis", ["row", "col"])
def test_hidden_indices_outside_the_data(tmp_path, axis):
    book = xlwt.Workbook()
    sheet = book.add_sheet("s")
    for row in range(3):
        for column in range(3):
            sheet.write(row, column, 1)
    for index in range(5, 60):
        getattr(sheet, axis)(index).hidden = True
    file_name = str(tmp_path / "hidden.xls")
    book.save(file_name)

    data = get_data(file_name, skip_hidden_row_and_column=True)

    assert data["s"] == [[1, 1, 1]] * 3
