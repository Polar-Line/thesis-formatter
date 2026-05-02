# tests/test_engine.py
import pytest
from unittest.mock import MagicMock, patch
from thesis_formatter.engine import Engine


def test_engine_loads_yaml(tmp_path):
    yaml_content = """
page:
  size: A4
  margins:
    top: 2.54cm
"""
    import yaml
    config_file = tmp_path / "config.yaml"
    config_file.write_text(yaml_content, encoding="utf-8")

    engine = Engine(str(config_file))
    assert engine.config["page"]["size"] == "A4"


def test_engine_apply_calls_registered_formatters(tmp_path):
    config_file = tmp_path / "config.yaml"
    config_file.write_text("page: {}\ndefaults: {}\n", encoding="utf-8")

    with (
        patch("thesis_formatter.engine.Document") as mock_doc_cls,
        patch("thesis_formatter.engine.all_formatters") as mock_all,
    ):
        mock_formatter = MagicMock()
        mock_formatter.config_key = "page"
        mock_all.return_value = [mock_formatter]

        mock_doc = MagicMock()
        mock_doc_cls.return_value = mock_doc

        engine = Engine(str(config_file))
        engine.apply("input.docx", "output.docx")

        mock_doc_cls.assert_called_once_with("input.docx")
        mock_formatter.apply.assert_called()
        mock_doc.save.assert_called_once_with("output.docx")
