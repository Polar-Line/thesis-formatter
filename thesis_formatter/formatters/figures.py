from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from thesis_formatter.formatters.base import Formatter, register

@register
class FiguresFormatter(Formatter):
    config_key = "figures"

    def extract(self, document) -> dict:
        return {
            "caption": {
                "font": {"east_asian": "宋体", "western": "Times New Roman"},
                "size": "10.5pt", "bold": True, "alignment": "center",
                "numbering": "图%1.%2", "position": "below",
                "spacing": {"before": "6pt", "after": "12pt"},
            },
            "note": {"size": "9pt", "alignment": "justify"},
        }

    def apply(self, document, config: dict) -> None:
        cap_cfg = config.get("caption", {})
        try:
            style = document.styles["caption"]
            if "size" in cap_cfg:
                style.font.size = Pt(float(str(cap_cfg["size"]).replace("pt", "")))
            if "bold" in cap_cfg:
                style.font.bold = cap_cfg["bold"]
            if "alignment" in cap_cfg:
                align_map = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT}
                style.paragraph_format.alignment = align_map.get(cap_cfg["alignment"], WD_ALIGN_PARAGRAPH.CENTER)
        except KeyError:
            pass
