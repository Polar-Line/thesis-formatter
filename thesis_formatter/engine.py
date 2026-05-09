"""核心引擎：读取 YAML 配置，分类段落，应用格式 + 分节"""

from __future__ import annotations

import logging
import re
import yaml
from pathlib import Path
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from docx.enum.text import WD_ALIGN_PARAGRAPH

from thesis_formatter.formatters import all_formatters
from thesis_formatter.classifier import Classifier, ParaRole, _RE_TOC_TITLE, is_toc_like
from thesis_formatter.units import apply_line_spacing, parse_pt

logger = logging.getLogger(__name__)

# 标题级别 → Word 内置样式名称
LEVEL_STYLE: dict[int, str] = {
    1: "Heading 1",
    2: "Heading 2",
    3: "Heading 3",
    4: "Heading 4",
    5: "Heading 5",
}

_RE_HEADING_LEVEL = re.compile(r'^\s*(\d+(?:\.\d+)*)\s*')

_ALIGN_MAP = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "justified": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


class Engine:
    """论文格式化核心引擎。

    读取 YAML 配置，对 .docx 文档执行：段落分类 → 格式应用 → 分节 → 页眉设置。
    """

    def __init__(self, config_path: str | Path) -> None:
        self.config_path = Path(config_path)
        self.config: dict = self._load_config()

    def _load_config(self) -> dict:
        with open(self.config_path, encoding="utf-8") as f:
            return yaml.safe_load(f)

    def apply(self, input_path: str, output_path: str,
              cover_pages: list[int] | None = None,
              template_path: str | None = None) -> None:
        doc = Document(input_path)

        # 1. 文档级设置
        for formatter in all_formatters():
            key = formatter.config_key
            if key in ("sections", "abstract", "cover", "equations", "misc"):
                continue
            if key in self.config:
                try:
                    formatter.apply(doc, self.config[key])
                except Exception as e:
                    logger.warning("格式化器 '%s' 执行失败: %s", key, e)

        # 2. 分类 + 识别章节边界（排除目录区域）
        classifier = Classifier(self.config)
        paras = doc.paragraphs
        in_toc = False
        toc_ended = False
        chapter_indices = []
        for i, para in enumerate(paras):
            t = para.text.strip()
            sn = para.style.name if para.style else ""
            if not t:
                continue
            # 追踪是否在目录区内
            if not toc_ended:
                if "toc" in sn.lower() or _RE_TOC_TITLE.match(t):
                    in_toc = True
                elif in_toc:
                    # 离开目录区：遇到非 toc 样式、非目录条目的长段落
                    if not is_toc_like(t) and len(t) > 15:
                        in_toc = False
                        toc_ended = True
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
                if prev_idx >= 0:
                    self._add_section_break(paras[prev_idx], doc)

        # 4. 段落格式 + 样式分配
        self._format_paragraphs(doc, classifier)

        # 5. 设置每个 section 的页眉
        self._apply_section_headers(doc, classifier)

        # 6. 最后插入封面页（格式化完成后，封面不受任何格式调整影响）
        if cover_pages and template_path:
            try:
                from thesis_formatter.cover_inserter import extract_pages, insert_cover
                source_doc = Document(template_path)
                elements = extract_pages(template_path, cover_pages)
                if elements:
                    insert_cover(doc, elements, source_doc)
                    logger.info("已插入封面页: %s", cover_pages)
            except Exception as e:
                logger.warning("封面页插入失败: %s", e)

        doc.save(output_path)

    def _add_section_break(self, para, doc: Document | None = None) -> None:
        """在指定段落后添加下一页分节符，页边距从文档第一个 section 继承"""
        pPr = para._p.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
            para._p.insert(0, pPr)
        # 先移除可能已存在的 sectPr
        existing = pPr.find(qn("w:sectPr"))
        if existing is not None:
            pPr.remove(existing)
        # 从文档第一个 section 读取页面属性，避免硬编码
        if doc and doc.sections:
            sec = doc.sections[0]
            pgSz = (f'w:w="{sec.page_width.twips}" w:h="{sec.page_height.twips}"')
            pgMar = (
                f'w:top="{sec.top_margin.twips}" w:right="{sec.right_margin.twips}"'
                f' w:bottom="{sec.bottom_margin.twips}" w:left="{sec.left_margin.twips}"'
                f' w:header="{sec.header_distance.twips}"'
                f' w:footer="{sec.footer_distance.twips}"'
                f' w:gutter="{sec.gutter.twips}"'
            )
        else:
            pgSz = 'w:w="11906" w:h="16838"'
            pgMar = (
                'w:top="1440" w:right="1803" w:bottom="1440" w:left="1803"'
                ' w:header="851" w:footer="992" w:gutter="283"'
            )
        sectPr = parse_xml(
            f'<w:sectPr {nsdecls("w")}>'
            f'<w:type w:val="nextPage"/>'
            f'<w:pgSz {pgSz}/>'
            f'<w:pgMar {pgMar}/>'
            f'</w:sectPr>'
        )
        pPr.append(sectPr)

    def _apply_section_headers(self, doc: Document, classifier: Classifier) -> None:
        """逐段扫描：跟踪当前section，遇到章标题就设为该节页眉"""
        sections = doc.sections
        paras = doc.paragraphs
        section_idx = 0
        current_chapter = ""
        section_header_set = [False] * len(sections)

        for para_idx, para in enumerate(paras):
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

    def _format_paragraphs(self, doc: Document, classifier: Classifier) -> None:
        headings_cfg = self.config.get("headings", [])
        body_cfg = self.config.get("body", {})
        ref_cfg = self.config.get("references", {})
        abstract_cfg = self.config.get("abstract", {})
        heading_map = {h["level"]: h for h in headings_cfg}

        for para_idx, para in enumerate(doc.paragraphs):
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
                entry_cfg = ref_cfg.get("entry", {})
                self._fmt_body(para, entry_cfg)
                if entry_cfg.get("hanging_indent"):
                    size_pt = parse_pt(entry_cfg.get("size", "10.5pt"))
                    self._hanging_indent(para, entry_cfg["hanging_indent"], size_pt)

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
        m = _RE_HEADING_LEVEL.match(text)
        if m and m.group(1):
            return min(m.group(1).count('.') + 1, 5)
        return 2

    def _clear_indent(self, para) -> None:  # noqa: ANN001 — para is a docx Paragraph
        """在 XML 级别彻底清除段落缩进。

        关键：必须同时清除 *Chars 属性（firstLineChars/leftChars），
        因为 Word 优先使用 *Chars 值，仅设 firstLine="0" 不够。
        """
        pPr = para._p.find(qn("w:pPr"))
        if pPr is None:
            pPr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
            para._p.insert(0, pPr)
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            # 强制清零绝对值
            ind.set(qn("w:firstLine"), "0")
            ind.set(qn("w:left"), "0")
            # 必须删除 *Chars 属性，否则 Word 优先使用它们
            for attr in ("w:firstLineChars", "w:leftChars",
                         "w:hanging", "w:hangingChars", "w:start"):
                if ind.get(qn(attr)) is not None:
                    del ind.attrib[qn(attr)]
        else:
            # 没有 ind 元素 → 显式写入零缩进
            ind = parse_xml(f'<w:ind {nsdecls("w")} w:firstLine="0" w:left="0"/>')
            pPr.append(ind)

    def _set_style(self, para, level: int) -> None:  # noqa: ANN001 — para is a docx Paragraph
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
        size_pt = parse_pt(cfg.get("size", "12pt"))
        bold = cfg.get("bold", False)
        ea = font_cfg.get("east_asian", "")
        we = font_cfg.get("western", "")
        heading_font = ea or we or "黑体"
        for run in para.runs:
            run.font.size = Pt(size_pt)
            run.font.bold = bold
            run.font.name = heading_font
            self._ea_font(run, heading_font)
        self._clear_indent(para)
        sp = cfg.get("spacing", {})
        pf = para.paragraph_format
        if "before" in sp:
            pf.space_before = Pt(parse_pt(sp["before"]))
        if "after" in sp:
            pf.space_after = Pt(parse_pt(sp["after"]))
        if "line" in sp:
            apply_line_spacing(pf, sp["line"])
        if "alignment" in cfg:
            pf.alignment = _ALIGN_MAP.get(cfg["alignment"])

    def _fmt_body(self, para, cfg: dict) -> None:
        if not cfg:
            return
        font_cfg = cfg.get("font", {})
        size_pt = parse_pt(cfg.get("size", "12pt"))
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
            apply_line_spacing(pf, ls)
        sl = cfg.get("spacing", {}).get("line")
        if sl and not ls:
            apply_line_spacing(pf, sl)

    def _fmt_inline(self, para, cfg: dict) -> None:
        # 始终清除缩进（无论 cfg 是否为空，避免样式级缩进"透出"）
        self._clear_indent(para)
        if not cfg:
            return
        font_cfg = cfg.get("font", {})
        size_str = cfg.get("size")
        bold = cfg.get("bold")
        for run in para.runs:
            if size_str:
                run.font.size = Pt(parse_pt(size_str))
            if bold is not None:
                run.font.bold = bold
            if font_cfg.get("east_asian"):
                self._ea_font(run, font_cfg["east_asian"])
            if font_cfg.get("western"):
                run.font.name = font_cfg["western"]
        sp = cfg.get("spacing", {})
        if "before" in sp:
            para.paragraph_format.space_before = Pt(parse_pt(sp["before"]))
        if "after" in sp:
            para.paragraph_format.space_after = Pt(parse_pt(sp["after"]))
        if "line" in sp:
            apply_line_spacing(para.paragraph_format, sp["line"])
        if "alignment" in cfg:
            para.paragraph_format.alignment = _ALIGN_MAP.get(cfg["alignment"])

    def _hanging_indent(self, para, indent_str: str, size_pt: float = 10.5) -> None:
        chars = float(str(indent_str).replace("chars", ""))
        pf = para.paragraph_format
        pf.first_line_indent = Pt(-chars * size_pt)
        pf.left_indent = Pt(chars * size_pt)

    def _ea_font(self, run, name: str) -> None:
        rpr = run._r.find(qn("w:rPr"))
        if rpr is None:
            rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
            run._r.insert(0, rpr)
        rfs = rpr.find(qn("w:rFonts"))
        if rfs is None:
            rfs = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rpr.insert(0, rfs)
        rfs.set(qn("w:eastAsia"), name)

    def dry_run(self, input_path: str,
                cover_pages: list[int] | None = None,
                template_path: str | None = None) -> dict:
        """试运行：分析文档但不写入输出，返回变更摘要。"""
        doc = Document(input_path)
        classifier = Classifier(self.config)
        paras = doc.paragraphs

        chapter_count = 0
        total = len([p for p in paras if p.text.strip()])
        for para in paras:
            t = para.text.strip()
            if not t:
                continue
            role = classifier.classify(t, para.style.name if para.style else "")
            if role == ParaRole.CHAPTER_HEADING:
                chapter_count += 1

        errors, warnings = self.validate_config()
        return {
            "total_paragraphs": total,
            "chapter_count": chapter_count,
            "section_breaks": chapter_count,
            "cover_pages": cover_pages,
            "config_warnings": warnings,
            "config_errors": errors,
        }

    def validate_config(self) -> tuple[list[str], list[str]]:
        """验证配置完整性。返回 (errors, warnings)。"""
        errors = []
        warnings = []
        required_keys = ("page", "defaults", "body")
        for key in required_keys:
            if key not in self.config:
                errors.append(f"缺少必要配置项: '{key}'")

        headings = self.config.get("headings", [])
        if headings:
            levels = {h.get("level") for h in headings}
            if 1 not in levels:
                warnings.append("headings 中缺少 level=1 的章标题定义，分节可能无法正确生成")
            if "numbering" in self.config and not any(
                h.get("numbering") for h in headings
            ):
                warnings.append("headings 中未定义 numbering，标题编号可能丢失")

        body_cfg = self.config.get("body", {})
        if body_cfg and "first_line_indent" not in body_cfg:
            warnings.append("body 中未定义 first_line_indent，正文段落可能没有首行缩进")

        if "references" not in self.config:
            warnings.append("缺少 references 配置，参考文献格式将不被调整")

        return errors, warnings
