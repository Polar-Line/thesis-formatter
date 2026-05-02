# thesis_formatter/formatters/headings.py
"""标题样式 + 多级编号 (Heading 1-9)"""

from docx.shared import Pt
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_line_spacing


@register
class HeadingsFormatter(Formatter):
    config_key = "headings"

    # Word 内置 heading 样式 ID: heading 1 → styleId="2", heading 2 → "3", ...
    STYLE_ID_MAP = {1: "2", 2: "3", 3: "4", 4: "5", 5: "6", 6: "7", 7: "8", 8: "9", 9: "10"}

    def extract(self, document) -> dict:
        headings = []
        for lvl in range(1, 10):
            style_id = self.STYLE_ID_MAP[lvl]
            try:
                style = document.styles[style_id]
            except KeyError:
                break
            font = style.font
            heading = {
                "level": lvl,
                "size": f"{font.size.pt}pt" if font.size else "12pt",
                "bold": font.bold or False,
            }
            # Extract font from XML
            rpr = style.element.find(qn("w:rPr"))
            if rpr is not None:
                rfs = rpr.find(qn("w:rFonts"))
                if rfs is not None:
                    ea = rfs.get(qn("w:eastAsia"))
                    we = rfs.get(qn("w:ascii"))
                    font_cfg = {}
                    if ea:
                        font_cfg["east_asian"] = ea
                    if we:
                        font_cfg["western"] = we
                    if font_cfg:
                        heading["font"] = font_cfg
                b = rpr.find(qn("w:b"))
                if b is not None:
                    heading["bold"] = True
            # Extract spacing
            ppr = style.element.find(qn("w:pPr"))
            if ppr is not None:
                spacing = ppr.find(qn("w:spacing"))
                if spacing is not None:
                    before = spacing.get(qn("w:before"))
                    after = spacing.get(qn("w:after"))
                    line = spacing.get(qn("w:line"))
                    sp_cfg = {}
                    if before:
                        sp_cfg["before"] = f"{int(before) / 20}pt"
                    if after:
                        sp_cfg["after"] = f"{int(after) / 20}pt"
                    if line:
                        sp_cfg["line"] = f"{int(line) / 20}pt"
                    if sp_cfg:
                        heading["spacing"] = sp_cfg
            # Extract numbering from numbering.xml
            numPr = ppr.find(qn("w:numPr")) if ppr is not None else None
            if numPr is not None:
                numId_elem = numPr.find(qn("w:numId"))
                if numId_elem is not None:
                    heading["has_numbering"] = True
            headings.append(heading)
        return headings

    def apply(self, document, config: list[dict]) -> None:
        for h_cfg in config:
            lvl = h_cfg["level"]
            style_id = self.STYLE_ID_MAP.get(lvl)
            if style_id is None:
                continue
            try:
                style = document.styles[style_id]
            except KeyError:
                continue
            # 字体/字号/加粗
            if "size" in h_cfg:
                size_pt = float(str(h_cfg["size"]).replace("pt", ""))
                style.font.size = Pt(size_pt)
            if "bold" in h_cfg:
                style.font.bold = h_cfg["bold"]
            # 东西方字体
            self._apply_font_xml(style, h_cfg)
            # 段落间距
            sp = h_cfg.get("spacing", {})
            pf = style.paragraph_format
            if "before" in sp:
                pf.space_before = Pt(float(str(sp["before"]).replace("pt", "")))
            if "after" in sp:
                pf.space_after = Pt(float(str(sp["after"]).replace("pt", "")))
            if "line" in sp:
                ls_val, ls_rule = parse_line_spacing(sp["line"])
                if ls_rule == "exact":
                    from docx.shared import Pt as PtShared
                    pf.line_spacing = PtShared(ls_val / 20)
                else:
                    pf.line_spacing = sp["line"]

    def _apply_font_xml(self, style, cfg: dict) -> None:
        font_cfg = cfg.get("font", {})
        if not font_cfg:
            return
        rpr = style.element.find(qn("w:rPr"))
        if rpr is None:
            rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
            style.element.append(rpr)
        rfs = rpr.find(qn("w:rFonts"))
        if rfs is None:
            rfs = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rpr.insert(0, rfs)
        if "western" in font_cfg:
            rfs.set(qn("w:ascii"), font_cfg["western"])
            rfs.set(qn("w:hAnsi"), font_cfg["western"])
        if "east_asian" in font_cfg:
            rfs.set(qn("w:eastAsia"), font_cfg["east_asian"])
        # 加粗
        if cfg.get("bold"):
            b = rpr.find(qn("w:b"))
            if b is None:
                b = parse_xml(f'<w:b {nsdecls("w")}/>')
                rpr.append(b)
