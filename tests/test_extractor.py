"""测试 Extractor — 从模板 .docx 提取格式规则"""
import pytest
from unittest.mock import MagicMock, patch


class TestExtractor:
    def test_extract_calls_all_formatters(self):
        from thesis_formatter.extractor import Extractor
        with patch("thesis_formatter.extractor.Document") as mock_doc_cls, \
             patch("thesis_formatter.extractor.all_formatters") as mock_all:
            mock_formatter = MagicMock()
            mock_formatter.config_key = "page"
            mock_formatter.extract.return_value = {"size": "A4"}
            mock_all.return_value = [mock_formatter]

            extractor = Extractor("template.docx")
            config = extractor.extract()

            assert "version" in config
            assert config["version"] == "1.0"
            assert config["page"] == {"size": "A4"}
            mock_formatter.extract.assert_called_once()

    def test_extract_empty_when_no_formatters_find_anything(self):
        from thesis_formatter.extractor import Extractor
        with patch("thesis_formatter.extractor.Document") as mock_doc_cls, \
             patch("thesis_formatter.extractor.all_formatters") as mock_all:
            mock_formatter = MagicMock()
            mock_formatter.config_key = "page"
            mock_formatter.extract.return_value = None  # No data found
            mock_all.return_value = [mock_formatter]

            extractor = Extractor("template.docx")
            config = extractor.extract()

            assert config == {"version": "1.0"}

    def test_save_writes_yaml(self, tmp_path):
        from thesis_formatter.extractor import Extractor
        with patch("thesis_formatter.extractor.Document"), \
             patch("thesis_formatter.extractor.all_formatters") as mock_all:
            mock_formatter = MagicMock()
            mock_formatter.config_key = "page"
            mock_formatter.extract.return_value = {"size": "A4"}
            mock_all.return_value = [mock_formatter]

            output = tmp_path / "config.yaml"
            extractor = Extractor("template.docx")
            extractor.save(str(output))

            assert output.exists()
            content = output.read_text(encoding="utf-8")
            assert "size: A4" in content
            assert "version: '1.0'" in content


class TestExtractorIntegration:
    def test_real_docx_extract(self):
        """使用真实 docx 文件进行烟雾测试"""
        from docx import Document
        from thesis_formatter.extractor import Extractor
        import tempfile
        import os

        # 创建一个最小的 docx 文件
        doc = Document()
        p = doc.add_paragraph("测试段落")
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as f:
            doc.save(f.name)
            temp_path = f.name

        try:
            extractor = Extractor(temp_path)
            config = extractor.extract()
            assert "version" in config
            # page formatter 应该从文档中提取到值
        finally:
            os.unlink(temp_path)
