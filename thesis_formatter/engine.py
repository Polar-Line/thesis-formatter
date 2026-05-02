# thesis_formatter/engine.py
"""核心引擎：读取 YAML 配置，按顺序调度 formatter 应用到目标文档"""

import yaml
from pathlib import Path
from docx import Document

from thesis_formatter.formatters import all_formatters


class Engine:
    def __init__(self, config_path: str | Path):
        self.config_path = Path(config_path)
        self.config = self._load_config()

    def _load_config(self) -> dict:
        with open(self.config_path, encoding="utf-8") as f:
            return yaml.safe_load(f)

    def apply(self, input_path: str, output_path: str) -> None:
        """将配置中的格式规则应用到输入文档，保存到输出路径"""
        doc = Document(input_path)

        for formatter in all_formatters():
            key = formatter.config_key
            if key in self.config:
                formatter.apply(doc, self.config[key])

        doc.save(output_path)

    def validate_config(self) -> list[str]:
        """验证配置完整性，返回警告列表"""
        warnings = []
        required_keys = {"page", "defaults", "body"}
        for key in required_keys:
            if key not in self.config:
                warnings.append(f"缺少必要配置项: '{key}'")
        return warnings
