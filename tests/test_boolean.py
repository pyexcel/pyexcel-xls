from io import BytesIO

import xlrd
import pytest
from pyexcel_xls import get_data, save_data


@pytest.mark.parametrize("auto_detect_int", [True, False])
def test_boolean_cell_types_survive_round_trip(auto_detect_int):
    workbook = BytesIO()
    save_data(workbook, {"flags": [[True, False, 1, 0]]})
    data = get_data(
        workbook, auto_detect_int=auto_detect_int, library="pyexcel-xls"
    )
    row = data["flags"][0]
    assert row[0] is True
    assert row[1] is False

    result = BytesIO()
    save_data(result, data)
    book = xlrd.open_workbook(file_contents=result.getvalue())
    assert list(book.sheet_by_index(0).row_types(0)) == [
        xlrd.XL_CELL_BOOLEAN,
        xlrd.XL_CELL_BOOLEAN,
        xlrd.XL_CELL_NUMBER,
        xlrd.XL_CELL_NUMBER,
    ]
