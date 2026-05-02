# tests/test_units.py
import pytest
from thesis_formatter.units import cm_to_dxa, pt_to_dxa, chars_to_dxa, dxa_to_cm, dxa_to_pt, parse_dimension


def test_cm_to_dxa():
    assert cm_to_dxa(2.54) == pytest.approx(1440, abs=1)


def test_pt_to_dxa():
    assert pt_to_dxa(12) == 240


def test_chars_to_dxa_two_chars_12pt():
    # 2 chars at 12pt = 2 * 12pt = 24pt = 480 DXA
    assert chars_to_dxa(2, font_size_pt=12) == 480


def test_parse_dimension_cm():
    assert parse_dimension("2.54cm") == pytest.approx(1440, abs=1)


def test_parse_dimension_pt():
    assert parse_dimension("12pt") == 240


def test_parse_dimension_chars():
    assert parse_dimension("2chars", font_size_pt=12) == 480
