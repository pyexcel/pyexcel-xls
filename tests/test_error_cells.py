from io import BytesIO

import xlwt
import pytest
from pyexcel_xls import get_data


@pytest.mark.parametrize(
    "code, error",
    [
        (0x00, "#NULL!"),
        (0x07, "#DIV/0!"),
        (0x0F, "#VALUE!"),
        (0x17, "#REF!"),
        (0x1D, "#NAME?"),
        (0x24, "#NUM!"),
        (0x2A, "#N/A"),
    ],
)
def test_error_cells_keep_their_error(code, error):
    book = xlwt.Workbook()
    book.add_sheet("Sheet1").row(0).set_cell_error(0, code)
    stream = BytesIO()
    book.save(stream)

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [[error]]
