import pytest
from pathlib import Path


@pytest.mark.integration
def test_extract_and_apply_roundtrip(tmp_path):
    """端到端测试：从郑大模板提取格式 → 应用到自身 → 验证输出"""
    template = Path(__file__).parent.parent / "郑大毕业论文（设计）模板-V2.docx"
    if not template.exists():
        pytest.skip("模板文件未找到")

    from thesis_formatter.extractor import Extractor
    from thesis_formatter.engine import Engine
    import yaml

    extractor = Extractor(str(template))
    config = extractor.extract()

    # 验证关键配置
    assert "page" in config
    assert config["page"]["size"] == "A4"
    assert "headings" in config
    assert len(config["headings"]) >= 3
    assert "body" in config

    # 保存配置并重新应用
    config_path = tmp_path / "config.yaml"
    with open(config_path, "w", encoding="utf-8") as f:
        yaml.dump(config, f, allow_unicode=True)

    output_path = tmp_path / "output.docx"
    engine = Engine(str(config_path))
    engine.apply(str(template), str(output_path))

    assert output_path.exists()
    assert output_path.stat().st_size > 0

    # 验证页边距保持不变
    from docx import Document
    doc = Document(str(output_path))
    section = doc.sections[0]
    assert section.top_margin.twips == 1440  # 2.54cm
    assert section.left_margin.twips == 1803  # 3.18cm
