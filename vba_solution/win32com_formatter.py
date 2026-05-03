"""win32com 方案：通过 COM 调用 Word 完整 API，弥补 python-docx 的限制。

依赖: pip install pywin32
运行环境: Windows + 已安装 Microsoft Word

优势:
- 完整访问 Word 对象模型（域代码、目录、样式继承等）
- 能正确处理图片、表格、公式、脚注
- 能执行 VBA 宏
"""

from __future__ import annotations

import sys
import time
from pathlib import Path

try:
    import win32com.client
    from win32com.client import constants
except ImportError:
    print("错误: 需要安装 pywin32: pip install pywin32")
    sys.exit(1)


class Win32ThesisFormatter:
    """通过 COM 自动化 Word 进行论文格式化。"""

    def __init__(self):
        self.word = None

    def _ensure_word(self):
        """确保 Word 应用程序已启动。"""
        if self.word is None:
            self.word = win32com.client.DispatchEx("Word.Application")
            self.word.Visible = False
            self.word.DisplayAlerts = 0  # wdAlertsNone

    def close(self):
        if self.word:
            self.word.Quit()
            self.word = None

    def format_with_template(self, thesis_path: str, template_path: str,
                              output_path: str = None, cover_pages: list[int] = None):
        """用模板格式化论文。

        Args:
            thesis_path: 论文 .docx 路径
            template_path: 模板 .docx 路径
            output_path: 输出路径（默认在原文件名后加 _formatted）
            cover_pages: 封面页码列表，如 [1, 2, 3]
        """
        self._ensure_word()

        if output_path is None:
            p = Path(thesis_path)
            output_path = str(p.parent / f"{p.stem}_formatted.docx")

        # 打开模板提取格式
        print(f"正在打开模板: {template_path}")
        tmpl_doc = self.word.Documents.Open(str(Path(template_path).resolve()), ReadOnly=True)

        # 提取格式规则
        fmt_rules = self._extract_rules(tmpl_doc)

        # 提取封面页
        cover_data = None
        if cover_pages:
            cover_data = self._extract_cover(tmpl_doc, cover_pages)

        tmpl_doc.Close(SaveChanges=False)

        # 打开论文
        print(f"正在打开论文: {thesis_path}")
        thesis_doc = self.word.Documents.Open(str(Path(thesis_path).resolve()))

        # 插入封面
        if cover_data:
            print(f"正在插入封面页: {cover_pages}")
            self._insert_cover(thesis_doc, cover_data, template_path, cover_pages)

        # 应用格式
        print("正在应用格式...")
        self._apply_rules(thesis_doc, fmt_rules)

        # 更新目录域
        self._update_toc(thesis_doc)

        # 保存
        thesis_doc.SaveAs2(str(Path(output_path).resolve()))
        thesis_doc.Close()

        print(f"格式化完成: {output_path}")

    def _extract_rules(self, tmpl_doc) -> dict:
        """从模板提取格式规则。"""
        rules = {}

        # 页面设置
        ps = tmpl_doc.Sections(1).PageSetup
        rules["page"] = {
            "width": ps.PageWidth,
            "height": ps.PageHeight,
            "top": ps.TopMargin,
            "bottom": ps.BottomMargin,
            "left": ps.LeftMargin,
            "right": ps.RightMargin,
            "gutter": ps.Gutter,
        }

        # 标题样式
        rules["headings"] = {}
        for level in range(1, 10):
            try:
                style = tmpl_doc.Styles(f"Heading {level}")
                rules["headings"][level] = {
                    "font_ea": style.Font.NameFarEast,
                    "font_ascii": style.Font.NameAscii,
                    "size": style.Font.Size,
                    "bold": style.Font.Bold,
                    "alignment": style.ParagraphFormat.Alignment,
                    "space_before": style.ParagraphFormat.SpaceBefore,
                    "space_after": style.ParagraphFormat.SpaceAfter,
                    "line_spacing": style.ParagraphFormat.LineSpacing,
                }
            except Exception:
                break

        # 正文样式
        try:
            normal = tmpl_doc.Styles("Normal")
            rules["body"] = {
                "font_ea": normal.Font.NameFarEast,
                "font_ascii": normal.Font.NameAscii,
                "size": normal.Font.Size,
                "line_spacing": normal.ParagraphFormat.LineSpacing,
                "first_indent": normal.ParagraphFormat.FirstLineIndent,
            }
        except Exception:
            pass

        return rules

    def _extract_cover(self, tmpl_doc, page_numbers: list[int]) -> list:
        """提取封面页内容。"""
        covers = []
        total_pages = tmpl_doc.ComputeStatistics(2)  # wdStatisticPages

        for pn in page_numbers:
            if pn < 1 or pn > total_pages:
                print(f"警告: 模板中不存在第 {pn} 页（共 {total_pages} 页）")
                continue

            # 定位到指定页
            start = tmpl_doc.GoTo(What=1, Which=1, Count=pn)  # wdGoToPage, wdGoToAbsolute

            if pn < total_pages:
                end = tmpl_doc.GoTo(What=1, Which=1, Count=pn + 1)
                rng = tmpl_doc.Range(start.Start, end.Start)
            else:
                rng = tmpl_doc.Range(start.Start, tmpl_doc.Content.End)

            covers.append(rng.Duplicate)

        return covers

    def _insert_cover(self, thesis_doc, covers: list, template_path: str, page_numbers: list[int]):
        """插入封面页到论文开头。"""
        insert_point = thesis_doc.Range(0, 0)

        for i, cover_rng in enumerate(covers):
            cover_rng.Copy()
            insert_point.Paste()

            if i < len(covers) - 1:
                # 移动到末尾，插入分页符
                insert_point = thesis_doc.Range(
                    thesis_doc.Content.End - 1,
                    thesis_doc.Content.End - 1
                )
                insert_point.InsertBreak(Type=1)  # wdPageBreak

        # 封面后分页
        insert_point = thesis_doc.Range(
            thesis_doc.Content.End - 1,
            thesis_doc.Content.End - 1
        )
        insert_point.InsertBreak(Type=1)

    def _apply_rules(self, doc, rules: dict):
        """应用格式规则到文档。"""
        # 1. 页面设置
        if "page" in rules:
            ps = rules["page"]
            for sec in doc.Sections:
                sp = sec.PageSetup
                sp.PageWidth = ps["width"]
                sp.PageHeight = ps["height"]
                sp.TopMargin = ps["top"]
                sp.BottomMargin = ps["bottom"]
                sp.LeftMargin = ps["left"]
                sp.RightMargin = ps["right"]
                if ps.get("gutter"):
                    sp.Gutter = ps["gutter"]

        # 2. 遍历段落，分类并格式化
        total = doc.Paragraphs.Count
        for i in range(1, total + 1):
            para = doc.Paragraphs(i)
            text = para.Range.Text.strip()

            if not text or len(text) <= 1:
                continue

            role = self._classify(text, para.Style)

            if role == "CHAPTER_HEADING" and 1 in rules.get("headings", {}):
                self._apply_heading(para, rules["headings"][1])
            elif role == "SECTION_HEADING":
                level = self._detect_level(text)
                if level in rules.get("headings", {}):
                    self._apply_heading(para, rules["headings"][level])
            elif role == "BODY" and "body" in rules:
                self._apply_body(para, rules["body"])
            elif role in ("ABSTRACT_TITLE_CN", "ABSTRACT_TITLE_EN"):
                self._apply_abstract_title(para, role)
            elif role == "REF_ENTRY":
                self._apply_ref_entry(para)

            if i % 100 == 0:
                print(f"  已处理 {i}/{total} 段落...")

        # 3. 插入分节符
        self._insert_section_breaks(doc)

    def _classify(self, text: str, style_name: str) -> str:
        """段落分类。"""
        if "toc" in str(style_name).lower():
            return "TOC"
        if "摘" in text and "要" in text and len(text) < 15:
            return "ABSTRACT_TITLE_CN"
        if "ABSTRACT" in text.upper() and len(text) < 15:
            return "ABSTRACT_TITLE_EN"
        if "参考" in text and "文献" in text and len(text) < 15:
            return "REF_TITLE"
        if text.startswith("[") or text.startswith("("):
            return "REF_ENTRY"
        if text.startswith("第") and "章" in text and len(text) < 30:
            return "CHAPTER_HEADING"
        if self._is_section_num(text):
            return "SECTION_HEADING"
        return "BODY"

    def _is_section_num(self, text: str) -> bool:
        parts = text.split(" ")[0].split(".")
        if len(parts) < 2:
            return False
        return all(p.isdigit() for p in parts)

    def _detect_level(self, text: str) -> int:
        num_part = text.split(" ")[0]
        dots = num_part.count(".")
        return min(dots + 1, 5)

    def _apply_heading(self, para, h: dict):
        f = para.Range.Font
        f.NameFarEast = h["font_ea"]
        f.NameAscii = h["font_ascii"]
        f.Size = h["size"]
        f.Bold = h["bold"]

        pf = para.Range.ParagraphFormat
        pf.Alignment = h["alignment"]
        pf.SpaceBefore = h["space_before"]
        pf.SpaceAfter = h["space_after"]
        pf.LineSpacing = h["line_spacing"]
        pf.FirstLineIndent = 0
        pf.LeftIndent = 0

    def _apply_body(self, para, b: dict):
        f = para.Range.Font
        f.NameFarEast = b["font_ea"]
        f.NameAscii = b["font_ascii"]
        f.Size = b["size"]

        pf = para.Range.ParagraphFormat
        pf.LineSpacing = b["line_spacing"]
        pf.FirstLineIndent = b["first_indent"]
        pf.Alignment = 3  # wdAlignParagraphJustify

    def _apply_abstract_title(self, para, role: str):
        f = para.Range.Font
        if role == "ABSTRACT_TITLE_CN":
            f.NameFarEast = "黑体"
            f.Size = 18
        else:
            f.NameAscii = "Arial"
            f.Size = 16
        f.Bold = True

        pf = para.Range.ParagraphFormat
        pf.Alignment = 1  # wdAlignParagraphCenter
        pf.FirstLineIndent = 0
        pf.LeftIndent = 0

    def _apply_ref_entry(self, para):
        f = para.Range.Font
        f.NameFarEast = "宋体"
        f.NameAscii = "Times New Roman"
        f.Size = 10.5

        pf = para.Range.ParagraphFormat
        pf.LineSpacingRule = 4  # wdLineSpaceExactly
        pf.LineSpacing = 16
        pf.FirstLineIndent = -21  # 约0.74cm
        pf.LeftIndent = 21

    def _insert_section_breaks(self, doc):
        """在章标题前插入分节符。"""
        total = doc.Paragraphs.Count
        for i in range(total, 1, -1):
            text = doc.Paragraphs(i).Range.Text.strip()
            if text.startswith("第") and "章" in text and len(text) < 30:
                if i > 1:
                    prev = doc.Paragraphs(i - 1).Range
                    prev.InsertBreak(Type=3)  # wdSectionBreakNextPage

    def _update_toc(self, doc):
        """更新文档中的目录域。"""
        for field in doc.Fields:
            if field.Type == 13:  # wdFieldTOC
                field.Update()
                print("  已更新目录域")


def main():
    """命令行入口。"""
    import argparse

    parser = argparse.ArgumentParser(description="论文格式化工具 (win32com 方案)")
    parser.add_argument("thesis", help="论文 .docx 路径")
    parser.add_argument("--template", "-t", required=True, help="模板 .docx 路径")
    parser.add_argument("-o", "--output", default=None, help="输出路径")
    parser.add_argument("--cover-page", default=None, help="封面页码（如 1 或 1,2,3）")

    args = parser.parse_args()

    cover_pages = None
    if args.cover_page:
        cover_pages = [int(x.strip()) for x in args.cover_page.split(",")]

    fmt = Win32ThesisFormatter()
    try:
        fmt.format_with_template(
            thesis_path=args.thesis,
            template_path=args.template,
            output_path=args.output,
            cover_pages=cover_pages,
        )
    finally:
        fmt.close()


if __name__ == "__main__":
    main()
