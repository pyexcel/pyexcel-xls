import datetime
from io import BytesIO

import xlrd
import xlwt
import pytest
from pyexcel_xls import get_data, save_data


@pytest.mark.parametrize(
    "duration",
    [
        datetime.timedelta(days=1),
        datetime.timedelta(hours=30, seconds=1),
        datetime.timedelta(hours=-30),
    ],
)
@pytest.mark.parametrize("skip_hidden", [True, False])
def test_long_duration_round_trip(duration, skip_hidden):
    stream = BytesIO()
    save_data(stream, {"Sheet1": [["total", duration]]})

    data = get_data(
        stream, library="pyexcel-xls", skip_hidden_row_and_column=skip_hidden
    )

    assert data["Sheet1"] == [["total", duration]]


def test_explicit_formatting_opt_out():
    stream = BytesIO()
    save_data(stream, {"Sheet1": [[datetime.timedelta(hours=30)]]})

    # Without the format, 1.25 cannot be distinguished from a calendar date.
    with pytest.raises(xlrd.xldate.XLDateAmbiguous):
        get_data(
            stream,
            library="pyexcel-xls",
            skip_hidden_row_and_column=False,
            formatting_info=False,
        )


def test_values_that_are_not_long_durations_do_not_change():
    row = [
        datetime.timedelta(hours=3),
        datetime.time(3, 4, 5),
        datetime.date(2020, 1, 2),
        datetime.datetime(2020, 1, 2, 3, 4, 5),
    ]
    stream = BytesIO()
    save_data(stream, {"Sheet1": [row]})

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [[datetime.time(3, 0)] + row[1:]]


@pytest.mark.parametrize("number_format", ["[h]:mm:ss", "[mm]:ss"])
def test_elapsed_time_formats(number_format):
    book = xlwt.Workbook()
    style = xlwt.easyxf(num_format_str=number_format)
    book.add_sheet("Sheet1").write(0, 0, 1.25, style)
    stream = BytesIO()
    book.save(stream)

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [[datetime.timedelta(hours=30)]]


@pytest.mark.parametrize("skip_hidden", [True, False])
def test_ambiguous_calendar_date_still_raises(skip_hidden):
    book = xlwt.Workbook()
    style = xlwt.easyxf(num_format_str="DD/MM/YY")
    book.add_sheet("Sheet1").write(0, 0, 5, style)
    stream = BytesIO()
    book.save(stream)

    with pytest.raises(xlrd.xldate.XLDateAmbiguous):
        get_data(
            stream,
            library="pyexcel-xls",
            skip_hidden_row_and_column=skip_hidden,
        )
