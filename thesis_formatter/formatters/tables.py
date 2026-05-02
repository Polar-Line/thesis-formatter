from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from thesis_formatter.formatters.base import Formatter, register

@register
class TablesFormatter(Formatter):
    config_key = "tables"

    def extract(self, document) -> dict:
        return {
            "caption": {
                "font": {"east_asian": "黑体", "western": "Times New Roman"},
                "size": "10.5pt", "bold": True, "alignment": "center",
                "numbering": "表%1.%2", "position": "above",
                "spacing": {"before": "6pt", "after": "6pt"},
            },
            "content": {"font": {"east_asian": "宋体"}, "size": "10.5pt"},
            "note": {"size": "9pt"},
            "borders": {
                "top": {"style": "single", "width": "1.5pt"},
                "bottom": {"style": "single", "width": "1.5pt"},
                "header_bottom": {"style": "single", "width": "0.75pt"},
                "left": "none", "right": "none",
                "inside_h": "none", "inside_v": "none",
            },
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
                top_w = int(float(borders.get("top", {}).get("width", "1.5pt").replace("pt", "")) * 8)
                bot_w = int(float(borders.get("bottom", {}).get("width", "1.5pt").replace("pt", "")) * 8)
                borders_elem.append(parse_xml(f'<w:top {nsdecls("w")} w:val="single" w:sz="{top_w}" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:left {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:bottom {nsdecls("w")} w:val="single" w:sz="{bot_w}" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:right {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:insideH {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
                borders_elem.append(parse_xml(f'<w:insideV {nsdecls("w")} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'))
        except KeyError:
            pass
