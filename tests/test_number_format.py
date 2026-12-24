"""表示形式 (number format) の反映に関するテスト。"""
import datetime as dt

import pytest

from excel2md.number_format import format_elapsed, format_number, format_text


@pytest.mark.parametrize("value, fmt, expected", [
    (0.1 + 0.2, "General", "0.3"),
    (3.0, "General", "3"),
    (1234567, "#,##0", "1,234,567"),
    (999, "#,##0", "999"),
    (0, "#,##0", "0"),
    (0, "#,###", ""),
    (1234567, '"¥"#,##0', "¥1,234,567"),
    (1234, "[$¥-411]#,##0", "¥1,234"),
    (-1234, "[$¥-411]#,##0;[Red]-[$¥-411]#,##0", "-¥1,234"),
    (-1234, "#,##0_);(#,##0)", "(1,234)"),
    (-1234, '#,##0;[Red]"▲"#,##0', "▲1,234"),
    (1234, '_ ¥* #,##0_ ;_ ¥* -#,##0_ ;_ ¥* "-"_ ;_ @_ ', "¥1,234"),
    (0, '_ ¥* #,##0_ ;_ ¥* -#,##0_ ;_ ¥* "-"_ ;_ @_ ', "¥-"),
    (3.14159, "0.00", "3.14"),
    (2.5, "0", "3"),
    (1.005, "0.00", "1.01"),
    (1.5, "0.0##", "1.5"),
    (-0.5, "0.00", "-0.50"),
    (0.5, ".00", ".50"),
    (12.5, ".00", "12.50"),
    (0.125, "0.0%", "12.5%"),
    (7, "0000", "0007"),
    (1234567, "000-0000", "123-4567"),
    (1234567, "#,##0,", "1,235"),
    (12345678, '0.0,,"百万円"', "12.3百万円"),
    (12, 'General"円"', "12円"),
    (12, '0"個"', "12個"),
    (12345, "0.00E+00", "1.23E+04"),
    (0.00012, "0.0E+00", "1.2E-04"),
    (9.99, "0.0E+00", "1.0E+01"),
    (150, '[>=100]"多"0;"少"0', "多150"),
    (50, '[>=100]"多"0;"少"0', "少50"),
    (5, "@", "5"),
    (1e300, "0", "1" + "0" * 300),
])
def test_format_number(value, fmt, expected):
    assert format_number(value, fmt) == expected


@pytest.mark.parametrize("value, fmt", [
    (0.5, "# ?/?"),      # 分数
    (5, ";;;"),          # 何も表示しない書式
    (45000, "yyyy/m/d"),
])
def test_unsupported_format_falls_back(value, fmt):
    assert format_number(value, fmt) is None


def test_format_text():
    assert format_text("田中", '@"様"') == "田中様"
    assert format_text("田中", "#,##0") == "田中"


@pytest.mark.parametrize("fmt, expected", [
    ("[h]:mm", "30:05"), ("[h]:mm:ss", "30:05:07"), ("[mm]:ss", "1805:07"),
])
def test_format_elapsed(fmt, expected):
    assert format_elapsed(dt.timedelta(hours=30, minutes=5, seconds=7), fmt) == expected
