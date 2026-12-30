import datetime
from io import BytesIO

import xlwt
import pytest
from pyexcel_xls import get_data, save_data


def test_midnight_round_trip():
    times = [
        datetime.time(23, 30),
        datetime.time(0, 0),
        datetime.time(0, 30),
    ]
    stream = BytesIO()
    save_data(stream, {"Sheet1": [["night bus"] + times]})

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [["night bus"] + times]


@pytest.mark.parametrize("dates_1904", [False, True])
def test_midnight_does_not_depend_on_the_date_system(dates_1904):
    book = xlwt.Workbook()
    book.dates_1904 = dates_1904
    style = xlwt.easyxf(num_format_str="HH:MM")
    book.add_sheet("Sheet1").write(0, 0, 0, style)
    stream = BytesIO()
    book.save(stream)

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [[datetime.time(0, 0)]]
