# tests/test_units.py
import pytest
from unittest.mock import MagicMock
import pytest
from thesis_formatter.units import (
    cm_to_dxa, pt_to_dxa, chars_to_dxa, dxa_to_cm, dxa_to_pt,
    parse_dimension, parse_line_spacing, parse_pt,
    mm_to_dxa, halfpt_to_pt, pt_to_halfpt, apply_line_spacing,
)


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


def test_parse_dimension_mm():
    assert parse_dimension("10mm") == pytest.approx(cm_to_dxa(1.0), abs=1)


def test_parse_dimension_invalid():
    with pytest.raises(ValueError, match="Cannot parse dimension"):
        parse_dimension("12px")


def test_mm_to_dxa():
    assert mm_to_dxa(25.4) == pytest.approx(1440, abs=1)


def test_dxa_to_cm_roundtrip():
    assert dxa_to_cm(1440) == pytest.approx(2.54, abs=0.01)


def test_dxa_to_pt():
    assert dxa_to_pt(240) == 12.0


def test_halfpt_to_pt():
    assert halfpt_to_pt(24) == 12.0


def test_pt_to_halfpt():
    assert pt_to_halfpt(12) == 24


def test_parse_pt_with_suffix():
    assert parse_pt("12pt") == 12.0


def test_parse_pt_without_suffix():
    assert parse_pt("10.5") == 10.5


def test_parse_pt_strips_whitespace():
    assert parse_pt(" 12pt ") == 12.0


def test_parse_line_spacing_exact():
    val, rule = parse_line_spacing("20pt")
    assert rule == "exact"
    assert val == 400  # 20 * 20 DXA_PER_PT


def test_parse_line_spacing_multiple():
    val, rule = parse_line_spacing("1.5")
    assert rule == "multiple"
    assert val == 360  # 240 * 1.5


def test_parse_line_spacing_single():
    val, rule = parse_line_spacing("1.0")
    assert rule == "multiple"
    assert val == 240


class TestApplyLineSpacing:
    def test_exact_spacing(self):
        pf = MagicMock()
        apply_line_spacing(pf, "20pt")
        from docx.shared import Pt
        assert pf.line_spacing == Pt(20.0)

    def test_multiple_spacing(self):
        pf = MagicMock()
        apply_line_spacing(pf, "1.5")
        assert pf.line_spacing == 1.5

    def test_single_spacing(self):
        pf = MagicMock()
        apply_line_spacing(pf, "1.0")
        assert pf.line_spacing == 1.0
