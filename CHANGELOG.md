# 更新日志

## v0.3.0 (2026-05-04)

### 代码质量重构

- **消除重复代码**：提取 `apply_line_spacing()` 公共函数到 `units.py`，`engine.py` 3 个方法和 `body.py`/`headings.py` 各消除了重复的行距逻辑
- **去重 `is_toc_like`**：删除 `engine.py` 中的 `_is_toc_entry` 静态方法，统一从 `classifier.py` 导入模块级函数
- **统一 pt 解析**：8 个格式化器文件全部改用 `parse_pt()` 替代手动 `float(str(...).replace("pt", ""))`
- **安全化 XML 构造**：`_ea_font()` 改用 `nsdecls("w")` 替代硬编码 XML 命名空间字符串

### 分类器改进

- **LRU 缓存**：`Classifier.classify()` 改用 `@lru_cache(maxsize=2048)` 替代无界手动 dict，防止大文档内存膨胀
- **安全默认值**：`_build_patterns()` 中 citation 配置缺失时安全回退为方括号格式 `[1]`

### 提取器改进

- `tables.py` 和 `figures.py` 的 `extract()` 现在真正从文档样式读取表格边框、题注字体和间距，仅在样式不存在时回退为硬编码默认值

### 新增功能

- **`--dry-run` 模式**：`apply` 和 `format` 子命令支持 `--dry-run` 标志，分析文档并打印变更摘要而不写入输出文件
- **改进配置验证**：`validate_config()` 返回 `(errors, warnings)` 元组，新增标题层级、首行缩进、参考文献等缺失检测
- **`__version__` 动态读取**：从 `importlib.metadata` 读取包版本，避免硬编码不同步

### 工程改进

- `pyproject.toml`：版本 `0.1.0` → `0.2.0`、添加 PyPI classifiers、添加 `[tool.ruff]` 配置
- `cli.py`：stdout 编码包装从模块级移入 `main()` 函数
- 测试从 53 个增至 71 个：新增 `test_extractor.py`、`test_cover_inserter.py`、`is_toc_like` 测试、`apply_line_spacing` 测试

---

## v0.2.0 (2026-05-03)

### 新增功能

- **封面页自动插入**：从模板中提取封面页（含图片/Logo），自动插入到论文初稿开头，支持多页封面（`--cover-page 1,2,3`）和交互式选择
- **图片关系重绑定**：跨文档复制封面时自动重新绑定图片 relationship ID，确保 Logo 等图片正常显示
- **改进的目录检测**：使用点号+页码模式匹配替代硬编码长度阈值，更准确地识别目录区域边界

### 问题修复

- **封面页重复分页符**：修复封面末尾已有分页符时又插入一个导致的"封面缩水"问题
- **分节符页面属性硬编码**：`_add_section_break()` 改为从文档读取页面尺寸和边距，不再硬编码 A4
- **悬挂缩进字号硬编码**：`_hanging_indent()` 改为从配置读取字号，不再固定 10.5pt
- **行距倍数处理缺失**：`_fmt_body()`/`_fmt_heading()`/`_fmt_inline()` 现在正确处理倍数行距（如 1.5 倍行距）
- **正则转义错误**：修复 `classifier.py` 中繁体中文关键词匹配的 `\\s` 转义 bug
- **行距解析返回值**：`parse_line_spacing()` 对倍数行距返回 `"multiple"` 而非 `"auto"`

### 通用化改造

- 移除所有学校特定引用，项目完全通用化——支持任意学校的论文格式模板
- `.gitignore` 增加 `.claude/settings.local.json` 和 `.remember/logs/`
- 设计文档和计划文档中的示例替换为通用名称

### 项目结构

- 新增 `thesis_formatter/cover_inserter.py` — 封面页提取与插入模块
- 新增 `tests/test_classifier.py` — 段落分类器单元测试
- 新增 `CHANGELOG.md` — 本文件

---

## v0.1.0 (2026-05-02)

初始版本发布。

- 从 Word 模板提取格式规则（`thesis-fmt extract`）
- 应用格式规则到论文（`thesis-fmt apply`）
- 一步到位格式化（`thesis-fmt format`）
- 配置验证（`thesis-fmt validate`）
- 14 个格式插件：页面、默认字体、分节、标题、正文、摘要、封面、目录、图表、公式、参考文献、脚注、附录、致谢
- 段落智能分类器：自动识别章标题、节标题、正文、参考文献、摘要、目录、图表题注等
- 单位换算：cm/mm/pt/chars ↔ DXA
- 53 个单元测试全部通过
