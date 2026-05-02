# thesis_formatter/formatters/defaults.py
"""文档级默认字体和字号"""

from docx.shared import Pt

from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import halfpt_to_pt, pt_to_halfpt


@register
class DefaultsFormatter(Formatter):
    config_key = "defaults"

    def extract(self, document) -> dict:
        style = document.styles["Normal"]
        font = style.font
        size_pt = font.size.pt if font.size else 10.5
        result = {"size": f"{size_pt}pt"}
        # 提取东西方字体
        rpr = style.element.find(
            ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts"
        )
        if rpr is not None:
            ea = rpr.get(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia"
            )
            we = rpr.get(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii"
            )
            if ea:
                result["east_asian"] = ea
            if we:
                result["western"] = we
        return result

    def apply(self, document, config: dict) -> None:
        style = document.styles["Normal"]
        if "size" in config:
            size_pt = float(config["size"].replace("pt", ""))
            style.font.size = Pt(size_pt)
        # python-docx 对 eastAsian 字体设置支持有限，通过 XML 操作
        rpr = style.element.find(
            ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr"
        )
        if rpr is None:
            rpr = style.element.makeelement(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr", {}
            )
            style.element.insert(0, rpr)
        rpr.clear()
        rfs = rpr.makeelement(
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts", {}
        )
        if "western" in config:
            rfs.set(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii",
                config["western"],
            )
            rfs.set(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hAnsi",
                config["western"],
            )
        if "east_asian" in config:
            rfs.set(
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia",
                config["east_asian"],
            )
        rpr.insert(0, rfs)
