import pytest
from pathlib import Path


@pytest.mark.integration
def test_extract_and_apply_roundtrip(tmp_path):
    """端到端测试：从模板提取格式 → 应用到自身 → 验证输出"""
    import yaml
    from docx import Document

    # 创建一个最小模板用于测试
    template_path = tmp_path / "template.docx"
    doc = Document()
    doc.save(str(template_path))

    from thesis_formatter.extractor import Extractor
    from thesis_formatter.engine import Engine

    extractor = Extractor(str(template_path))
    config = extractor.extract()

    assert "page" in config
    assert "body" in config

    config_path = tmp_path / "config.yaml"
    with open(config_path, "w", encoding="utf-8") as f:
        yaml.dump(config, f, allow_unicode=True)

    output_path = tmp_path / "output.docx"
    engine = Engine(str(config_path))
    engine.apply(str(template_path), str(output_path))

    assert output_path.exists()
    assert output_path.stat().st_size > 0
