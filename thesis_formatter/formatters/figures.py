from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_pt

@register
class FiguresFormatter(Formatter):
    config_key = "figures"

    def extract(self, document) -> dict:
        cap_cfg = self._extract_caption_style(document)
        return {
            "caption": cap_cfg,
            "note": {"size": "9pt", "alignment": "justify"},
        }

    def _extract_caption_style(self, document) -> dict:
        """从 'caption' 样式提取图题注格式"""
        try:
            style = document.styles["caption"]
            font = style.font
            cap = {
                "font": {"east_asian": "宋体", "western": "Times New Roman"},
                "size": f"{font.size.pt}pt" if font.size else "10.5pt",
                "bold": font.bold or False,
                "alignment": "center",
                "numbering": "图%1.%2",
                "position": "below",
                "spacing": {"before": "6pt", "after": "12pt"},
            }
            pf = style.paragraph_format
            if pf.space_before:
                cap["spacing"]["before"] = f"{pf.space_before.pt}pt"
            if pf.space_after:
                cap["spacing"]["after"] = f"{pf.space_after.pt}pt"
            rpr = style.element.find(qn("w:rPr"))
            if rpr is not None:
                rfs = rpr.find(qn("w:rFonts"))
                if rfs is not None:
                    ea = rfs.get(qn("w:eastAsia"))
                    we = rfs.get(qn("w:ascii"))
                    if ea:
                        cap["font"]["east_asian"] = ea
                    if we:
                        cap["font"]["western"] = we
            return cap
        except KeyError:
            return {
                "font": {"east_asian": "宋体", "western": "Times New Roman"},
                "size": "10.5pt", "bold": True, "alignment": "center",
                "numbering": "图%1.%2", "position": "below",
                "spacing": {"before": "6pt", "after": "12pt"},
            }

    def apply(self, document, config: dict) -> None:
        cap_cfg = config.get("caption", {})
        try:
            style = document.styles["caption"]
            if "size" in cap_cfg:
                style.font.size = Pt(parse_pt(cap_cfg["size"]))
            if "bold" in cap_cfg:
                style.font.bold = cap_cfg["bold"]
            if "alignment" in cap_cfg:
                align_map = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT}
                style.paragraph_format.alignment = align_map.get(cap_cfg["alignment"], WD_ALIGN_PARAGRAPH.CENTER)
        except KeyError:
            pass
