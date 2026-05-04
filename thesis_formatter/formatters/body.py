from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE
from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import apply_line_spacing, parse_dimension, parse_line_spacing, parse_pt

@register
class BodyFormatter(Formatter):
    config_key = "body"

    def extract(self, document) -> dict:
        style = None
        for s in document.styles:
            if s.name and "正文" in s.name and s.type == WD_STYLE_TYPE.PARAGRAPH:
                style = s
                break
        if style is None:
            style = document.styles["Normal"]
        font = style.font
        result = {
            "font": {"east_asian": "宋体", "western": "Times"},
            "size": f"{font.size.pt}pt" if font.size else "12pt",
            "alignment": "justified",
        }
        pf = style.paragraph_format
        if pf.first_line_indent:
            result["first_line_indent"] = f"{pf.first_line_indent.pt / 12:.0f}chars"
        if pf.line_spacing:
            result["spacing"] = {"line": f"{pf.line_spacing}pt"}
        return result

    def apply(self, document, config: dict) -> None:
        style = document.styles["Normal"]
        if "size" in config:
            style.font.size = Pt(parse_pt(config["size"]))
        pf = style.paragraph_format
        if "first_line_indent" in config:
            val = config["first_line_indent"]
            if isinstance(val, str) and "chars" in val:
                chars = float(val.replace("chars", ""))
                size = parse_pt(config.get("size", "12pt"))
                pf.first_line_indent = Pt(chars * size)
        if "spacing" in config and "line" in config["spacing"]:
            apply_line_spacing(pf, config["spacing"]["line"])
