"""核心引擎：读取 YAML 配置，分类段落，应用格式 + 分节"""

import yaml
from pathlib import Path
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.enum.text import WD_ALIGN_PARAGRAPH

from thesis_formatter.formatters import all_formatters
from thesis_formatter.classifier import Classifier, ParaRole
from thesis_formatter.units import parse_line_spacing

# 标题级别 → Word 内置样式名称
LEVEL_STYLE = {
    1: "Heading 1",
    2: "Heading 2",
    3: "Heading 3",
    4: "Heading 4",
    5: "Heading 5",
}


class Engine:
    def __init__(self, config_path: str | Path):
        self.config_path = Path(config_path)
        self.config = self._load_config()

    def _load_config(self) -> dict:
        with open(self.config_path, encoding="utf-8") as f:
            return yaml.safe_load(f)

    def apply(self, input_path: str, output_path: str) -> None:
        doc = Document(input_path)

        # 1. 文档级设置
        for formatter in all_formatters():
            key = formatter.config_key
            if key in ("sections", "abstract", "cover", "equations", "misc"):
                continue
            if key in self.config:
                try:
                    formatter.apply(doc, self.config[key])
                except Exception:
                    pass

        # 2. 分类 + 识别章节边界（排除目录区域）
        classifier = Classifier(self.config)
        paras = doc.paragraphs
        in_toc = False
        chapter_indices = []
        for i, para in enumerate(paras):
            t = para.text.strip()
            sn = para.style.name if para.style else ""
            if not t:
                continue
            # 追踪是否在目录区内
            if "toc" in sn.lower() or (len(t) < 10 and "目" in t and "录" in t):
                in_toc = True
            if in_toc and "toc" not in sn.lower() and len(t) > 100:
                in_toc = False  # 离开目录区
            if in_toc:
                continue
            role = classifier.classify(t, sn)
            if role == ParaRole.CHAPTER_HEADING:
                chapter_indices.append(i)

        # 3. 在每个章标题前插入分节符（在它前一个段落上）
        if chapter_indices:
            for idx in chapter_indices:
                # 找到该章标题前最后一个有内容的段落
                prev_idx = idx - 1
                while prev_idx >= 0 and not paras[prev_idx].text.strip():
                    prev_idx -= 1
                if prev_idx >= 1:  # 不在封面区域前插分节符
                    self._add_section_break(paras[prev_idx])

        # 4. 段落格式 + 样式分配
        self._format_paragraphs(doc, classifier)

        # 5. 设置每个 section 的页眉
        self._apply_section_headers(doc, classifier)

        doc.save(output_path)

    def _add_section_break(self, para) -> None:
        """在指定段落后添加下一页分节符"""
        pPr = para._p.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
            para._p.insert(0, pPr)
        # 先移除可能已存在的 sectPr
        existing = pPr.find(qn("w:sectPr"))
        if existing is not None:
            pPr.remove(existing)
        sectPr = parse_xml(
            f'<w:sectPr {nsdecls("w")}>'
            f'<w:type w:val="nextPage"/>'
            f'<w:pgSz w:w="11906" w:h="16838"/>'
            f'<w:pgMar w:top="1440" w:right="1803" w:bottom="1440" w:left="1803"'
            f' w:header="851" w:footer="992" w:gutter="283"/>'
            f'</w:sectPr>'
        )
        pPr.append(sectPr)

    def _apply_section_headers(self, doc, classifier: Classifier) -> None:
        """逐段扫描：跟踪当前section，遇到章标题就设为该节页眉"""
        sections = doc.sections
        paras = doc.paragraphs
        section_idx = 0
        current_chapter = ""
        section_header_set = [False] * len(sections)

        for para in paras:
            t = para.text.strip()
            sn = para.style.name if para.style else ""
            if not t or "toc" in sn.lower():
                # 检查分节符（目录区也可能有分节符）
                pPr = para._p.find(qn("w:pPr"))
                if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                    section_idx += 1
                continue

            role = classifier.classify(t, sn)

            # 遇到章标题或后置标题 → 设置当前 section 的页眉
            is_major_heading = role in (ParaRole.CHAPTER_HEADING, ParaRole.REF_TITLE,
                                        ParaRole.APPENDIX_TITLE, ParaRole.ACKNOWLEDGMENTS_TITLE)
            if is_major_heading and section_idx < len(sections) and not section_header_set[section_idx]:
                section = sections[section_idx]
                header = section.header
                header.is_linked_to_previous = False
                if header.paragraphs:
                    p = header.paragraphs[0]
                    p.clear()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.left_indent = Pt(0)
                    run = p.add_run(t)
                    run.font.size = Pt(10.5)
                section_header_set[section_idx] = True

            # 检查段落是否包含分节符（本节结束，进入下一节）
            pPr = para._p.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
                section_idx += 1

    def _format_paragraphs(self, doc, classifier: Classifier) -> None:
        headings_cfg = self.config.get("headings", [])
        body_cfg = self.config.get("body", {})
        ref_cfg = self.config.get("references", {})
        abstract_cfg = self.config.get("abstract", {})
        heading_map = {h["level"]: h for h in headings_cfg}

        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue

            role = classifier.classify(text, para.style.name if para.style else "")

            if role == ParaRole.CHAPTER_HEADING:
                h = heading_map.get(1)
                if h:
                    self._set_style(para, 1)
                    self._fmt_heading(para, h)

            elif role == ParaRole.SECTION_HEADING:
                lvl = self._heading_level(text)
                h = heading_map.get(lvl)
                if h:
                    self._set_style(para, lvl)
                    self._fmt_heading(para, h)

            elif role == ParaRole.BODY:
                self._fmt_body(para, body_cfg)

            elif role == ParaRole.ABSTRACT_TITLE_CN:
                self._fmt_inline(para, abstract_cfg.get("chinese", {}).get("title", {}))
            elif role == ParaRole.ABSTRACT_TITLE_EN:
                self._fmt_inline(para, abstract_cfg.get("english", {}).get("title", {}))
            elif role == ParaRole.ABSTRACT_KEYWORDS_CN:
                self._fmt_inline(para, abstract_cfg.get("chinese", {}).get("keywords", {}))
            elif role == ParaRole.ABSTRACT_KEYWORDS_EN:
                self._fmt_inline(para, abstract_cfg.get("english", {}).get("keywords", {}))
            elif role == ParaRole.ABSTRACT_CONTENT_CN:
                self._fmt_inline(para, abstract_cfg.get("chinese", {}).get("content", {}))
            elif role == ParaRole.ABSTRACT_CONTENT_EN:
                self._fmt_inline(para, abstract_cfg.get("english", {}).get("content", {}))

            elif role == ParaRole.REF_TITLE:
                self._set_style(para, 1)
                self._fmt_inline(para, ref_cfg.get("title", {}))
            elif role == ParaRole.REF_ENTRY:
                self._fmt_body(para, ref_cfg.get("entry", {}))
                if ref_cfg.get("entry", {}).get("hanging_indent"):
                    self._hanging_indent(para, ref_cfg["entry"]["hanging_indent"])

            elif role == ParaRole.TOC_TITLE:
                self._fmt_inline(para, self.config.get("toc", {}).get("title", {}))
            elif role == ParaRole.TOC_ENTRY:
                pass

            elif role == ParaRole.FIGURE_CAPTION:
                self._fmt_inline(para, self.config.get("figures", {}).get("caption", {}))
            elif role == ParaRole.TABLE_CAPTION:
                self._fmt_inline(para, self.config.get("tables", {}).get("caption", {}))
            elif role == ParaRole.APPENDIX_TITLE:
                self._set_style(para, 1)
                misc = self.config.get("misc", {})
                self._fmt_inline(para, misc.get("appendix", {}).get("title", {}))
            elif role == ParaRole.ACKNOWLEDGMENTS_TITLE:
                self._set_style(para, 1)
                misc = self.config.get("misc", {})
                self._fmt_inline(para, misc.get("acknowledgments", {}).get("title", {}))

    def _heading_level(self, text: str) -> int:
        import re
        m = re.match(r'^\s*(\d+(?:\.\d+)*)\s*', text)
        if m and m.group(1):
            return min(m.group(1).count('.') + 1, 5)
        return 2

    def _set_style(self, para, level: int) -> None:
        """只设置大纲级别（用于目录生成），不改变段落样式名（避免 Word 内置样式覆盖我们的格式）"""
        pPr = para._p.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
            para._p.insert(0, pPr)
        # 清除旧的大纲级别
        old = pPr.find(qn("w:outlineLvl"))
        if old is not None:
            pPr.remove(old)
        outline = parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="{level - 1}"/>')
        pPr.append(outline)

    def _fmt_heading(self, para, cfg: dict) -> None:
        font_cfg = cfg.get("font", {})
        size_pt = float(str(cfg.get("size", "12pt")).replace("pt", ""))
        bold = cfg.get("bold", False)
        ea = font_cfg.get("east_asian", "")
        we = font_cfg.get("western", "")
        heading_font = ea or we or "黑体"
        for run in para.runs:
            run.font.size = Pt(size_pt)
            run.font.bold = bold
            run.font.name = heading_font
            self._ea_font(run, heading_font)
        # 清除原标题可能带的首行缩进
        pf = para.paragraph_format
        pf.first_line_indent = Pt(0)
        pf.left_indent = Pt(0)
        sp = cfg.get("spacing", {})
        pf = para.paragraph_format
        if "before" in sp:
            pf.space_before = Pt(float(str(sp["before"]).replace("pt", "")))
        if "after" in sp:
            pf.space_after = Pt(float(str(sp["after"]).replace("pt", "")))
        if "line" in sp:
            v, rule = parse_line_spacing(sp["line"])
            if rule == "exact":
                pf.line_spacing = Pt(v / 20)
        if "alignment" in cfg:
            a = {"center": WD_ALIGN_PARAGRAPH.CENTER, "left": WD_ALIGN_PARAGRAPH.LEFT,
                 "justified": WD_ALIGN_PARAGRAPH.JUSTIFY}
            pf.alignment = a.get(cfg["alignment"])

    def _fmt_body(self, para, cfg: dict) -> None:
        if not cfg:
            return
        font_cfg = cfg.get("font", {})
        size_pt = float(str(cfg.get("size", "12pt")).replace("pt", ""))
        for run in para.runs:
            run.font.size = Pt(size_pt)
            if font_cfg.get("east_asian"):
                self._ea_font(run, font_cfg["east_asian"])
            if font_cfg.get("western"):
                run.font.name = font_cfg["western"]
        pf = para.paragraph_format
        indent = cfg.get("first_line_indent")
        if indent and isinstance(indent, str) and "chars" in indent:
            chars = float(indent.replace("chars", ""))
            pf.first_line_indent = Pt(chars * size_pt)
        ls = cfg.get("line_spacing")
        if ls:
            v, rule = parse_line_spacing(ls)
            if rule == "exact":
                pf.line_spacing = Pt(v / 20)
        sl = cfg.get("spacing", {}).get("line")
        if sl and not ls:
            v, rule = parse_line_spacing(sl)
            if rule == "exact":
                pf.line_spacing = Pt(v / 20)

    def _fmt_inline(self, para, cfg: dict) -> None:
        if not cfg:
            return
        font_cfg = cfg.get("font", {})
        size_str = cfg.get("size")
        bold = cfg.get("bold")
        for run in para.runs:
            if size_str:
                run.font.size = Pt(float(str(size_str).replace("pt", "")))
            if bold is not None:
                run.font.bold = bold
            if font_cfg.get("east_asian"):
                self._ea_font(run, font_cfg["east_asian"])
            if font_cfg.get("western"):
                run.font.name = font_cfg["western"]
        pf = para.paragraph_format
        pf.first_line_indent = Pt(0)  # 清除原标题带的首行缩进
        pf.left_indent = Pt(0)
        sp = cfg.get("spacing", {})
        if "before" in sp:
            pf.space_before = Pt(float(str(sp["before"]).replace("pt", "")))
        if "after" in sp:
            pf.space_after = Pt(float(str(sp["after"]).replace("pt", "")))
        if "line" in sp:
            v, rule = parse_line_spacing(sp["line"])
            if rule == "exact":
                pf.line_spacing = Pt(v / 20)

    def _hanging_indent(self, para, indent_str: str) -> None:
        chars = float(str(indent_str).replace("chars", ""))
        pf = para.paragraph_format
        pf.first_line_indent = Pt(-chars * 10.5)
        pf.left_indent = Pt(chars * 10.5)

    def _ea_font(self, run, name: str) -> None:
        rpr = run._r.find(qn("w:rPr"))
        if rpr is None:
            rpr = parse_xml(
                '<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
            )
            run._r.insert(0, rpr)
        rfs = rpr.find(qn("w:rFonts"))
        if rfs is None:
            rfs = parse_xml(
                '<w:rFonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>'
            )
            rpr.insert(0, rfs)
        rfs.set(qn("w:eastAsia"), name)

    def validate_config(self) -> list[str]:
        warnings = []
        for key in ("page", "defaults", "body"):
            if key not in self.config:
                warnings.append(f"缺少必要配置项: '{key}'")
        return warnings
