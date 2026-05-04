from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_pt

@register
class TablesFormatter(Formatter):
    config_key = "tables"

    def extract(self, document) -> dict:
        # 从文档中提取表格边框样式
        borders = self._extract_borders(document)
        # 尝试从 caption 样式提取题注格式
        cap_cfg = self._extract_caption_style(document)
        return {
            "caption": cap_cfg,
            "content": {"font": {"east_asian": "宋体"}, "size": "10.5pt"},
            "note": {"size": "9pt"},
            "borders": borders,
        }

    def _extract_caption_style(self, document) -> dict:
        """从文档 'caption' 样式提取题注格式"""
        try:
            style = document.styles["caption"]
            font = style.font
            cap = {
                "font": {"east_asian": "黑体", "western": "Times New Roman"},
                "size": f"{font.size.pt}pt" if font.size else "10.5pt",
                "bold": font.bold or False,
                "alignment": "center",
                "numbering": "表%1.%2",
                "position": "above",
                "spacing": {"before": "6pt", "after": "6pt"},
            }
            pf = style.paragraph_format
            if pf.space_before:
                cap["spacing"]["before"] = f"{pf.space_before.pt}pt"
            if pf.space_after:
                cap["spacing"]["after"] = f"{pf.space_after.pt}pt"
            # 从 XML 提取字体信息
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
                "font": {"east_asian": "黑体", "western": "Times New Roman"},
                "size": "10.5pt", "bold": True, "alignment": "center",
                "numbering": "表%1.%2", "position": "above",
                "spacing": {"before": "6pt", "after": "6pt"},
            }

    def _extract_borders(self, document) -> dict:
        """从文档 'Table Grid' 样式提取表格边框设置"""
        try:
            style = document.styles["Table Grid"]
            tbl_pr = style.element.find(qn("w:tblPr"))
            if tbl_pr is not None:
                borders_elem = tbl_pr.find(qn("w:tblBorders"))
                if borders_elem is not None:
                    result = {}
                    for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
                        edge_el = borders_elem.find(qn(f"w:{edge}"))
                        if edge_el is not None:
                            val = edge_el.get(qn("w:val"))
                            sz = edge_el.get(qn("w:sz"))
                            if val == "none":
                                result[edge.replace("H", "_h").replace("V", "_v")] = "none"
                            else:
                                result[edge.replace("H", "_h").replace("V", "_v")] = {
                                    "style": val or "single",
                                    "width": f"{int(sz or 0) / 8}pt",
                                }
                    return result if result else self._default_borders()
        except KeyError:
            pass
        return self._default_borders()

    @staticmethod
    def _default_borders() -> dict:
        return {
            "top": {"style": "single", "width": "1.5pt"},
            "bottom": {"style": "single", "width": "1.5pt"},
            "header_bottom": {"style": "single", "width": "0.75pt"},
            "left": "none", "right": "none",
            "inside_h": "none", "inside_v": "none",
        }

    def apply(self, document, config: dict) -> None:
        borders = config.get("borders", {})
        try:
            style = document.styles["Table Grid"]
            tbl_pr = style.element.find(qn("w:tblPr"))
            if tbl_pr is not None:
                borders_elem = tbl_pr.find(qn("w:tblBorders"))
                if borders_elem is None:
                    borders_elem = parse_xml(f'<w:tblBorders {nsdecls("w")}></w:tblBorders>')
                    tbl_pr.append(borders_elem)
                else:
                    borders_elem.clear()
                top_w = int(parse_pt(borders.get("top", {}).get("width", "1.5pt")) * 8)
                bot_w = int(parse_pt(borders.get("bottom", {}).get("width", "1.5pt")) * 8)
                borders_elem.append(parse_xml(f'<w:top {nsdecls("w")} w:val="single" w:sz="{top_w}" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:left {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:bottom {nsdecls("w")} w:val="single" w:sz="{bot_w}" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:right {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:insideH {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:insideV {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
        except KeyError:
            pass
