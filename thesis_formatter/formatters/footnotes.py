from docx.shared import Pt
from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_pt

@register
class FootnotesFormatter(Formatter):
    config_key = "footnotes"

    def extract(self, document) -> dict:
        try:
            style = document.styles["footnote text"]
            return {
                "font": {"east_asian": "宋体", "western": "Times New Roman"},
                "size": f"{style.font.size.pt}pt" if style.font.size else "9pt",
                "alignment": "justify",
                "spacing": {"before": "0pt", "after": "0pt", "line": "1.0"},
            }
        except KeyError:
            return {"size": "9pt"}

    def apply(self, document, config: dict) -> None:
        try:
            style = document.styles["footnote text"]
            if "size" in config:
                style.font.size = Pt(parse_pt(config["size"]))
        except KeyError:
            pass
