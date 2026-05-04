from docx.shared import Pt
from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_pt

@register
class TOCFormatter(Formatter):
    config_key = "toc"

    def extract(self, document) -> dict:
        result = {
            "title": {"font": {"east_asian": "黑体"}, "size": "16pt", "bold": True, "alignment": "center"},
            "levels": [],
        }
        toc_styles = {"toc 1": 1, "toc 2": 2, "toc 3": 3}
        for style_name, level in toc_styles.items():
            try:
                style = document.styles[style_name]
                font = style.font
                level_cfg = {
                    "level": level,
                    "size": f"{font.size.pt}pt" if font.size else "10.5pt",
                    "dot_leader": True,
                }
                pf = style.paragraph_format
                if pf.first_line_indent:
                    chars = int(pf.first_line_indent.pt / 12)
                    level_cfg["indent"] = f"{chars}chars"
                result["levels"].append(level_cfg)
            except KeyError:
                pass
        return result

    def apply(self, document, config: dict) -> None:
        for level_cfg in config.get("levels", []):
            lvl = level_cfg["level"]
            style_name = f"toc {lvl}"
            try:
                style = document.styles[style_name]
                if "size" in level_cfg:
                    style.font.size = Pt(parse_pt(level_cfg["size"]))
                if "indent" in level_cfg:
                    val = level_cfg["indent"]
                    if isinstance(val, str) and "chars" in val:
                        chars = float(val.replace("chars", ""))
                        style.paragraph_format.first_line_indent = Pt(chars * 12)
            except KeyError:
                pass
