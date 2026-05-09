# CLAUDE.md — Thesis Formatter 项目约定

## 项目概述

通用毕业论文格式自动调整工具。输入任意学校的论文格式模板 + 学生论文初稿，自动输出符合格式要求的论文终稿。

## 技术栈

- Python 3.10+，使用 `from __future__ import annotations`
- 核心依赖：python-docx、PyYAML
- 构建：setuptools（pyproject.toml）
- 测试：pytest
- Lint/Format：ruff（target py310, line-length 100）

## 常用命令

```bash
pip install -e ".[dev]"          # 安装（开发模式）
python -m pytest tests/ -v       # 运行测试
python -m ruff check thesis_formatter/   # lint
python -m ruff format thesis_formatter/  # format
thesis-fmt format 论文.docx -t 模板.docx -o 输出.docx  # CLI 使用
```

## 架构

- `cli.py` — argparse CLI 入口
- `engine.py` — 核心引擎（段落分类 → 格式应用 → 分节 → 页眉）
- `extractor.py` — 从模板 .docx 提取格式规则 → YAML
- `classifier.py` — 段落智能分类器（LRU 缓存）
- `cover_inserter.py` — 封面页提取与插入（含图片重绑定）
- `units.py` — 单位换算（cm/mm/pt/chars ↔ DXA）
- `formatters/` — 14 个格式插件，通过 `@register` 装饰器自动注册

## 插件系统

每个 formatter 继承 `Formatter` 基类，实现 `config_key`、`extract()`、`apply()`。
在 `formatters/__init__.py` 中按导入顺序注册，顺序即执行优先级。

## 代码风格

- 中文注释和文档字符串
- 类型注解：使用 `str | None` 而非 `Optional[str]`
- 不要在模块顶层导入 docx.shared（延迟导入避免副作用）
- XML 操作使用 `qn()` 和 `nsdecls()`，不要硬编码命名空间字符串
- 行距统一使用 `units.apply_line_spacing()`，不要重复实现
- pt 解析统一使用 `units.parse_pt()`，不要手动 `float(str(...).replace("pt", ""))`

## 测试

71 个测试，覆盖分类器、引擎、提取器、封面插入、单位换算、集成轮询。
修改代码后务必运行 `python -m pytest tests/ -v` 确认全部通过。
