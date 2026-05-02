from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE
from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_dimension, parse_line_spacing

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
            style.font.size = Pt(float(str(config["size"]).replace("pt", "")))
        pf = style.paragraph_format
        if "first_line_indent" in config:
            val = config["first_line_indent"]
            if isinstance(val, str) and "chars" in val:
                chars = float(val.replace("chars", ""))
                size = float(str(config.get("size", "12pt")).replace("pt", ""))
                pf.first_line_indent = Pt(chars * size)
        if "spacing" in config and "line" in config["spacing"]:
            ls_val, ls_rule = parse_line_spacing(config["spacing"]["line"])
            if ls_rule == "exact":
                pf.line_spacing = Pt(ls_val / 20)
