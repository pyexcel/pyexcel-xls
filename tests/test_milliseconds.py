import datetime
from io import BytesIO

import xlwt
import pytest
from pyexcel_xls import get_data, save_data


@pytest.mark.parametrize(
    "value",
    [
        datetime.datetime(2020, 1, 2, 3, 4, 5, 250000),
        datetime.datetime(2020, 1, 2, 23, 59, 59, 900000),
        datetime.datetime(2020, 1, 2, 0, 0, 0, 1000),
        datetime.time(3, 4, 5, 500000),
        datetime.time(23, 59, 59, 999000),
        datetime.timedelta(hours=30, milliseconds=5),
    ],
)
def test_milliseconds_round_trip(value):
    stream = BytesIO()
    save_data(stream, {"Sheet1": [["at", value]]})

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [["at", value]]


@pytest.mark.parametrize(
    "serial, expected",
    [
        (43832.99999884259, datetime.datetime(2020, 1, 2, 23, 59, 59, 900000)),
        (43832.99999999999, datetime.date(2020, 1, 3)),
        (43832.5, datetime.datetime(2020, 1, 2, 12)),
        (43832, datetime.date(2020, 1, 2)),
    ],
)
def test_read_dates_close_to_midnight(serial, expected):
    book = xlwt.Workbook()
    style = xlwt.easyxf(num_format_str="YYYY-MM-DD HH:MM:SS.000")
    book.add_sheet("Sheet1").write(0, 0, serial, style)
    stream = BytesIO()
    book.save(stream)

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [[expected]]
