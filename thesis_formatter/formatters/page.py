# thesis_formatter/formatters/page.py
"""页面格式：纸张大小、页边距、装订线"""

from docx.shared import Cm, Mm
from docx.enum.section import WD_ORIENT

from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_dimension, dxa_to_cm


@register
class PageFormatter(Formatter):
    config_key = "page"

    PAGE_SIZES = {
        "A4": (21.0, 29.7),
        "A3": (29.7, 42.0),
        "Letter": (21.59, 27.94),
        "B5": (17.6, 25.0),
    }

    def extract(self, document) -> dict:
        section = document.sections[0]
        result = {
            "size": self._detect_page_size(section),
            "margins": {
                "top": f"{dxa_to_cm(section.top_margin.twips)}cm",
                "bottom": f"{dxa_to_cm(section.bottom_margin.twips)}cm",
                "left": f"{dxa_to_cm(section.left_margin.twips)}cm",
                "right": f"{dxa_to_cm(section.right_margin.twips)}cm",
            }
        }
        gutter = section.gutter.twips
        if gutter > 0:
            result["gutter"] = f"{dxa_to_cm(gutter)}cm"
        return result

    def _detect_page_size(self, section) -> str:
        w = section.page_width.cm
        h = section.page_height.cm
        for name, (pw, ph) in self.PAGE_SIZES.items():
            if abs(w - pw) < 0.5 and abs(h - ph) < 0.5:
                return name
        return f"{w:.1f}x{h:.1f}cm"

    def apply(self, document, config: dict) -> None:
        for section in document.sections:
            if "size" in config and config["size"] in self.PAGE_SIZES:
                w, h = self.PAGE_SIZES[config["size"]]
                section.page_width = Cm(w)
                section.page_height = Cm(h)
            m = config.get("margins", {})
            if "top" in m:
                section.top_margin = Cm(float(m["top"].replace("cm", "")))
            if "bottom" in m:
                section.bottom_margin = Cm(float(m["bottom"].replace("cm", "")))
            if "left" in m:
                section.left_margin = Cm(float(m["left"].replace("cm", "")))
            if "right" in m:
                section.right_margin = Cm(float(m["right"].replace("cm", "")))
            if "gutter" in config:
                val = float(config["gutter"].replace("cm", ""))
                section.gutter = Cm(val)
