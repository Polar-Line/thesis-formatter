# thesis_formatter/formatters/sections.py
"""分节管理：页眉、页脚、页码格式"""

from docx.shared import Pt
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

from thesis_formatter.formatters.base import Formatter, register
from thesis_formatter.units import parse_pt


@register
class SectionsFormatter(Formatter):
    config_key = "sections"

    PAGE_NUMBER_FMT_MAP = {
        "decimal": "decimal",
        "upperRoman": "upperRoman",
        "lowerRoman": "lowerRoman",
        "chineseCounting": "chineseCountingThousand",
    }

    def extract(self, document) -> dict:
        sections_config = []
        for i, section in enumerate(document.sections):
            sec_cfg = {"id": f"section_{i}"}
            # 提取页眉
            header = section.header
            if header and not header.is_linked_to_previous:
                texts = [p.text for p in header.paragraphs if p.text.strip()]
                if texts:
                    sec_cfg["header"] = {
                        "text": texts[0],
                        "font": {"east_asian": "宋体", "western": "Times New Roman"},
                        "size": "10.5pt",
                        "alignment": "center",
                    }
            # 提取页脚/页码
            sect_pr = section._sectPr
            pg_num_type = sect_pr.find(qn("w:pgNumType"))
            if pg_num_type is not None:
                fmt = pg_num_type.get(qn("w:fmt")) or "decimal"
                pn_cfg = {}
                for key, val in self.PAGE_NUMBER_FMT_MAP.items():
                    if val == fmt:
                        pn_cfg["format"] = key
                        break
                if not pn_cfg:
                    pn_cfg["format"] = "decimal"
                start = pg_num_type.get(qn("w:start"))
                if start and start != "1":
                    pn_cfg["start"] = int(start)
                sec_cfg["footer"] = {"page_number": pn_cfg}
            sections_config.append(sec_cfg)
        return sections_config

    def apply(self, document, config: list[dict]) -> None:
        current_count = len(document.sections)
        needed = len(config)
        # 添加缺失的 section
        for _ in range(current_count, needed):
            document.add_section()
        # 应用每个 section 的配置
        for i, sec_cfg in enumerate(config):
            section = document.sections[i]
            self._apply_section(section, sec_cfg)

    def _apply_section(self, section, config: dict) -> None:
        # 页眉
        header_cfg = config.get("header")
        if header_cfg is None:
            section.different_first_page_header_footer = True
            section.header.is_linked_to_previous = False
        elif isinstance(header_cfg, dict) and "text" in header_cfg:
            header = section.header
            header.is_linked_to_previous = False
            text = header_cfg["text"]
            if header.paragraphs:
                p = header.paragraphs[0]
                p.clear()
                run = p.add_run(text)
                if "size" in header_cfg:
                    size_pt = parse_pt(header_cfg["size"])
                    run.font.size = Pt(size_pt)

        # 页脚/页码
        footer_cfg = config.get("footer")
        if footer_cfg:
            pn_cfg = footer_cfg.get("page_number")
            if pn_cfg:
                sect_pr = section._sectPr
                pg_num = sect_pr.find(qn("w:pgNumType"))
                if pg_num is None:
                    pg_num = parse_xml(f'<w:pgNumType {nsdecls("w")}/>')
                    sect_pr.append(pg_num)
                fmt = self.PAGE_NUMBER_FMT_MAP.get(pn_cfg.get("format", "decimal"), "decimal")
                pg_num.set(qn("w:fmt"), fmt)
                if "start" in pn_cfg and "continuation" not in pn_cfg:
                    pg_num.set(qn("w:start"), str(pn_cfg["start"]))

                # 在页脚中插入页码域
                footer = section.footer
                footer.is_linked_to_previous = False
                if footer.paragraphs:
                    p = footer.paragraphs[0]
                    p.clear()
                    p.alignment = 1  # center
                    fldChar_begin = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
                    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
                    fldChar_separate = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
                    fldChar_end = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
                    run = p.add_run()
                    run._r.append(fldChar_begin)
                    run2 = p.add_run()
                    run2._r.append(instrText)
                    run3 = p.add_run()
                    run3._r.append(fldChar_separate)
                    run4 = p.add_run("1")
                    run5 = p.add_run()
                    run5._r.append(fldChar_end)
