# thesis_formatter/units.py
"""单位换算: 用户可读单位 ↔ Word 内部 DXA/EMU"""

import re

# 换算常量
CM_PER_INCH = 2.54
DXA_PER_INCH = 1440
PT_PER_INCH = 72
EMU_PER_INCH = 914400
DXA_PER_PT = DXA_PER_INCH / PT_PER_INCH  # 20
EMU_PER_DXA = EMU_PER_INCH / DXA_PER_INCH  # 635


def cm_to_dxa(cm: float) -> int:
    return round(cm / CM_PER_INCH * DXA_PER_INCH)


def mm_to_dxa(mm: float) -> int:
    return cm_to_dxa(mm / 10)


def pt_to_dxa(pt: float) -> int:
    return round(pt * DXA_PER_PT)


def chars_to_dxa(chars: float, font_size_pt: float = 12) -> int:
    return round(chars * font_size_pt * DXA_PER_PT)


def dxa_to_cm(dxa: int) -> float:
    return round(dxa / DXA_PER_INCH * CM_PER_INCH, 2)


def dxa_to_pt(dxa: int) -> float:
    return round(dxa / DXA_PER_PT, 1)


def halfpt_to_pt(halfpt: int) -> float:
    return halfpt / 2


def pt_to_halfpt(pt: float) -> int:
    return round(pt * 2)


def parse_dimension(value: str, font_size_pt: float = 12) -> int:
    """Parse '2.54cm', '12pt', '2chars', '1.5cm' → DXA integer"""
    value = str(value).strip().lower()
    if value.endswith("cm"):
        return cm_to_dxa(float(value[:-2]))
    elif value.endswith("mm"):
        return mm_to_dxa(float(value[:-2]))
    elif value.endswith("pt"):
        return pt_to_dxa(float(value[:-2]))
    elif value.endswith("chars"):
        return chars_to_dxa(float(value[:-5]), font_size_pt)
    raise ValueError(f"Cannot parse dimension: {value}")


def parse_pt(value, default: float = 12.0) -> float:
    """解析 pt 值字符串为浮点数: '12pt' → 12.0, '10.5' → 10.5"""
    return float(str(value).replace("pt", "").strip())


def apply_line_spacing(paragraph_format, value) -> None:
    """将行距值（如 '20pt' 或 '1.5'）应用到段落格式对象上。"""
    from docx.shared import Pt
    v, rule = parse_line_spacing(value)
    if rule == "exact":
        paragraph_format.line_spacing = Pt(v / 20)
    elif rule == "multiple":
        paragraph_format.line_spacing = v / 240


def parse_line_spacing(value) -> tuple:
    """Parse line spacing: '20pt' → (400, 'exact'), '1.5' → (360, 'multiple'), '1.0' → (240, 'multiple')"""
    value = str(value).strip().lower()
    if value.endswith("pt"):
        return (round(float(value[:-2]) * DXA_PER_PT), "exact")
    else:
        ratio = float(value)
        return (round(240 * ratio), "multiple")
