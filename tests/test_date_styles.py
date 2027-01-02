import datetime
from io import BytesIO

import pytest
import xlrd

from pyexcel_xls import get_data, save_data


@pytest.mark.parametrize("compression", [0, 1, 2])
def test_repeated_date_styles_across_sheets(compression):
    row = [
        datetime.date(2020, 1, 2),
        datetime.datetime(2020, 1, 2, 3, 4, 5, 250000),
        datetime.time(3, 4, 5, 500000),
        datetime.timedelta(hours=30, milliseconds=5),
    ]
    # Together these sheets exceed the XLS style limit if each cell
    # gets a new style, even though only four formats are needed.
    sheets = {"First": [row] * 512, "Second": [row] * 512}
    stream = BytesIO()
    save_data(stream, sheets, style_compression=compression)
    assert get_data(stream, library="pyexcel-xls") == sheets

    book = xlrd.open_workbook(
        file_contents=stream.getvalue(), formatting_info=True
    )
    first, second = book.sheets()
    for col in range(len(row)):
        assert first.cell_xf_index(0, col) == second.cell_xf_index(0, col)
