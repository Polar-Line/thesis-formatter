# thesis_formatter/formatters/base.py
"""Formatter 抽象基类与注册机制"""

from abc import ABC, abstractmethod


class Formatter(ABC):
    """所有格式模块继承此类。引擎通过 config_key 找到对应的 formatter。"""

    @property
    @abstractmethod
    def config_key(self) -> str:
        """YAML 配置中的顶级 key，如 'page', 'headings', 'body'"""
        ...

    @abstractmethod
    def extract(self, document) -> dict:
        """从模板 .docx 提取格式规则，返回配置字典片段"""
        ...

    @abstractmethod
    def apply(self, document, config: dict) -> None:
        """将配置中的规则应用到目标 .docx 文档"""
        ...


# 全局注册表: config_key → Formatter 子类
_registry: dict[str, type[Formatter]] = {}
# 缓存已创建的 formatter 实例（formatters 是无状态的，复用即可）
_instances: dict[str, Formatter] = {}


def register(cls: type[Formatter]) -> type[Formatter]:
    """装饰器：注册 Formatter 子类"""
    instance = cls()
    _registry[instance.config_key] = cls
    _instances[instance.config_key] = instance
    return cls


def get_formatter(config_key: str) -> Formatter | None:
    """按 config_key 查找 formatter 实例"""
    return _instances.get(config_key)


def all_formatters() -> list[Formatter]:
    """按优先级顺序返回所有已注册的 formatter 实例"""
    return list(_instances.values())
