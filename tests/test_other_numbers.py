from io import BytesIO
from numbers import Integral
from fractions import Fraction

import pytest
from pyexcel_xls import get_data, save_data


class Count:
    """an integer that is not an int, as numpy.int64 is"""

    def __init__(self, value):
        self.value = value

    def __int__(self):
        return self.value


Integral.register(Count)


@pytest.mark.parametrize(
    "value, expected",
    [
        (Count(3), 3),
        (Fraction(1, 4), 0.25),
        (True, True),
    ],
)
def test_write_other_numbers(value, expected):
    stream = BytesIO()
    save_data(stream, {"Sheet1": [["value", value]]})

    data = get_data(stream, library="pyexcel-xls")

    assert data["Sheet1"] == [["value", expected]]
    assert type(data["Sheet1"][0][1]) is type(expected)
