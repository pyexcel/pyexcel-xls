import os

import pytest
import xlwt

from pyexcel_xls import get_data


def test_hidden_rows_and_columns_are_skipped_by_default(tmp_path):
    book = xlwt.Workbook()
    sheet = book.add_sheet("sales")
    for row, amount in enumerate([40, 60, 100]):
        sheet.write(row, 0, amount)
        sheet.write(row, 1, "notes")
    sheet.row(2).hidden = True  # subtotal
    sheet.col(1).hidden = True
    path = str(tmp_path / "sales.xls")
    book.save(path)

    assert get_data(path)["sales"] == [[40], [60]]
    assert get_data(path, skip_hidden_row_and_column=False)["sales"] == [
        [40, "notes"],
        [60, "notes"],
        [100, "notes"],
    ]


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


@pytest.mark.parametrize("skip_hidden", [False, True])
def test_ragged_rows_with_hidden_column(tmp_path, skip_hidden):
    book = xlwt.Workbook()
    sheet = book.add_sheet("s")
    sheet.col(1).hidden = True
    sheet.write(0, 0, "short")
    sheet.write(2, 2, "last")
    path = str(tmp_path / "ragged.xls")
    book.save(path)

    options = {"skip_hidden_row_and_column": skip_hidden}
    expected = get_data(path, **options)
    assert get_data(path, ragged_rows=True, **options) == expected
