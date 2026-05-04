"""测试 cover_inserter — 封面页提取与插入"""
import pytest
from unittest.mock import MagicMock, patch


class TestCoverInserterHelpers:
    def test_has_page_break_true(self):
        from thesis_formatter.cover_inserter import _has_page_break
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls, qn

        p = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:br w:type="page"/></w:r></w:p>')
        assert _has_page_break(p) is True

    def test_has_page_break_false(self):
        from thesis_formatter.cover_inserter import _has_page_break
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        p = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:t>Hello</w:t></w:r></w:p>')
        assert _has_page_break(p) is False

    def test_has_section_break_true(self):
        from thesis_formatter.cover_inserter import _has_section_break
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        p = parse_xml(
            f'<w:p {nsdecls("w")}>'
            f'<w:pPr><w:sectPr/></w:pPr>'
            f'</w:p>'
        )
        assert _has_section_break(p) is True

    def test_is_page_break_para(self):
        from thesis_formatter.cover_inserter import _is_page_break_para
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        p = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:br w:type="page"/></w:r></w:p>')
        assert _is_page_break_para(p) is True

    def test_make_page_break_para(self):
        from thesis_formatter.cover_inserter import _make_page_break_para
        para = _make_page_break_para()
        assert para is not None
        # 应该是一个 XML 元素
        assert para.tag.endswith("}p")


class TestExtractPages:
    def test_extract_single_page(self):
        from thesis_formatter.cover_inserter import extract_pages
        from docx import Document
        import tempfile
        import os

        doc = Document()
        doc.add_paragraph("封面内容")
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as f:
            doc.save(f.name)
            temp_path = f.name

        try:
            elements = extract_pages(temp_path, [1])
            assert len(elements) >= 1
        finally:
            os.unlink(temp_path)

    def test_extract_nonexistent_page(self):
        from thesis_formatter.cover_inserter import extract_pages
        from docx import Document
        import tempfile
        import os

        doc = Document()
        doc.add_paragraph("只有一页")
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as f:
            doc.save(f.name)
            temp_path = f.name

        try:
            elements = extract_pages(temp_path, [99])
            assert elements == []
        finally:
            os.unlink(temp_path)
