# thesis_formatter/extractor.py
"""从模板 .docx 提取格式规则 → YAML"""

from pathlib import Path
import yaml
from docx import Document

from thesis_formatter.formatters import all_formatters


class Extractor:
    def __init__(self, template_path: str):
        self.doc = Document(template_path)

    def extract(self) -> dict:
        config = {"version": "1.0"}
        for formatter in all_formatters():
            fragment = formatter.extract(self.doc)
            if fragment:
                config[formatter.config_key] = fragment
        return config

    def save(self, output_path: str) -> None:
        config = self.extract()
        with open(output_path, "w", encoding="utf-8") as f:
            yaml.dump(config, f, allow_unicode=True, default_flow_style=False, sort_keys=False)
