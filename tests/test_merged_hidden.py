from io import BytesIO

import xlwt
import pytest
from pyexcel_xls import get_data


def read_plants(hidden_rows=(), hidden_columns=(), value="Pune"):
    book = xlwt.Workbook()
    sheet = book.add_sheet("Stock")
    sheet.write_merge(0, 2, 0, 1, value)
    for row, part in enumerate(["Bolt", "Nut", "Gear"]):
        sheet.write(row, 2, part)
    for row in hidden_rows:
        sheet.row(row).hidden = True
    for column in hidden_columns:
        sheet.col(column).hidden = True
    stream = BytesIO()
    book.save(stream)
    stream.seek(0)
    data = get_data(
        stream,
        detect_merged_cells=True,
        skip_hidden_row_and_column=True,
        library="pyexcel-xls",
    )
    return data["Stock"]


@pytest.mark.parametrize(
    "hidden_rows, hidden_columns, expected",
    [
        ([0], [], [["Pune", "Pune", "Nut"], ["Pune", "Pune", "Gear"]]),
        ([], [0], [["Pune", "Bolt"], ["Pune", "Nut"], ["Pune", "Gear"]]),
        ([0], [0], [["Pune", "Nut"], ["Pune", "Gear"]]),
        ([1], [1], [["Pune", "Bolt"], ["Pune", "Gear"]]),
    ],
)
def test_merged_value_with_hidden_cells(hidden_rows, hidden_columns, expected):
    assert read_plants(hidden_rows, hidden_columns) == expected


def test_merged_number_is_converted_when_first_row_is_hidden():
    rows = read_plants(hidden_rows=[0], value=7)

    assert rows == [[7, 7, "Nut"], [7, 7, "Gear"]]
    assert type(rows[0][0]) is int


def test_blank_merged_range_outside_the_data():
    book = xlwt.Workbook()
    sheet = book.add_sheet("Stock")
    sheet.write(0, 0, "Bolt")
    sheet.merge(5, 6, 3, 4)
    stream = BytesIO()
    book.save(stream)
    stream.seek(0)

    data = get_data(stream, detect_merged_cells=True, library="pyexcel-xls")

    assert data["Stock"] == [["Bolt"], [], [], [], [], [], []]
