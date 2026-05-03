# 毕业论文格式自动调整工具 — 设计文档

## 概述

一个通用的毕业论文格式调整工具。用户提供学校格式模板 (.docx)，工具自动提取格式规则生成 YAML 配置文件，然后将规则应用到目标论文 .docx 上。

**核心理念**：格式提取 → YAML 配置 → 格式应用，三步解耦。

## 技术栈

- **语言**：Python 3.10+
- **依赖**：`python-docx`（Word 文档读写）、`PyYAML`（配置解析）
- **界面**：命令行工具（CLI）
- **分发**：pip 安装或直接运行

## 项目结构

```
thesis-formatter/
├── thesis_formatter/
│   ├── __init__.py
│   ├── cli.py              # CLI 入口 (argparse)
│   ├── extractor.py         # 从 .docx 模板提取格式 → YAML
│   ├── engine.py            # 核心引擎：读取 YAML，调度 formatter
│   ├── formatters/
│   │   ├── __init__.py
│   │   ├── base.py          # Formatter 抽象基类
│   │   ├── page.py          # 页面设置
│   │   ├── defaults.py      # 默认字体
│   │   ├── headings.py      # 标题样式 + 多级编号
│   │   ├── body.py          # 正文段落
│   │   ├── figures.py       # 图表题注
│   │   ├── tables.py        # 三线表
│   │   ├── equations.py     # 公式编号
│   │   ├── references.py    # 参考文献格式 + 上标引用
│   │   ├── toc.py           # 目录样式
│   │   ├── sections.py      # 分节 + 页眉页脚 + 页码
│   │   ├── cover.py         # 封面页
│   │   └── abstract.py      # 摘要/关键词
│   └── units.py             # 单位换算 (cm/pt/dxa/emu)
├── configs/
│   └── example_config.yaml        # 示例配置
├── tests/
│   └── ...
├── pyproject.toml
└── README.md
```

## CLI 命令设计

```bash
# 1. 从模板提取格式规则
thesis-fmt extract 学校模板.docx -o 学校格式.yaml

# 2. 应用格式到论文
thesis-fmt apply 我的论文.docx -c 学校格式.yaml -o 格式化后论文.docx

# 3. 一步到位（extract + apply）
thesis-fmt format 我的论文.docx --template 学校模板.docx

# 4. 验证配置完整性
thesis-fmt validate 学校格式.yaml
```

## YAML 配置 Schema（完整版）

```yaml
# ============================================================
# 毕业论文格式配置文件
# 版本: 1.0
# 每个学校/学院维护一份
# ============================================================

version: "1.0"
# school: "可选元数据，仅用于标识来源学校"

# ===== 页面设置 =====
page:
  size: A4
  margins:
    top: 2.54cm
    bottom: 2.54cm
    left: 3.18cm
    right: 3.18cm
  gutter: 0.5cm           # 装订线
  header_margin: 1.5cm
  footer_margin: 1.75cm

# ===== 文档默认字体 =====
defaults:
  western: Times New Roman
  east_asian: 宋体
  size: 10.5pt             # 五号
  color: auto

# ===== 封面页 =====
cover:
  chinese:
    logo: true
    fields:
      font: { east_asian: 黑体 }
      size: 14pt
      bold: true
      alignment: left
    title:
      font: { east_asian: 黑体 }
      size: 22pt           # 二号
      bold: true
      alignment: center
  english:
    title_font: { western: Times New Roman }
    title_size: 16pt
    fields:
      font: { western: Times New Roman }
      size: 14pt

# ===== 声明页 =====
declaration:
  title:
    font: { east_asian: 黑体 }
    size: 16pt
    bold: true
    alignment: center
  body:
    size: 12pt
    alignment: justify
  signature:
    font: { east_asian: 宋体 }
    size: 16pt

# ===== 摘要 =====
abstract:
  chinese:
    title:
      font: { east_asian: 黑体 }
      size: 18pt           # 小二
      bold: true
      alignment: center
      spacing: { before: 18pt, after: 18pt, line: 1.5 }
    content:
      font: { east_asian: 宋体 }
      size: 12pt
      line_spacing: 20pt
    keywords:
      label: "关键词："
      label_bold: true
      size: 12pt
      line_spacing: 20pt
  english:
    title:
      font: { western: Arial }
      size: 16pt           # 三号
      bold: true
      alignment: center
      spacing: { before: 18pt, after: 18pt, line: 1.5 }
    content:
      font: { western: Times New Roman }
      size: 12pt
      line_spacing: 20pt
    keywords:
      label: "Key words: "
      label_bold: true
      size: 12pt

# ===== 目录 =====
toc:
  title:
    font: { east_asian: 黑体 }
    size: 16pt             # 三号
    bold: true
    alignment: center
    spacing: { before: 18pt, after: 18pt, line: 1.5 }
  levels:
    - level: 1
      font: { east_asian: 黑体 }
      size: 14pt           # 四号
      indent: 0chars
      dot_leader: true
      spacing: { before: 6pt, after: 0pt, line: 1.0 }
    - level: 2
      font: { east_asian: 黑体 }
      size: 12pt           # 小四
      indent: 2chars
      dot_leader: true
      spacing: { before: 6pt, after: 0pt, line: 1.0 }
    - level: 3
      font: { east_asian: 黑体 }
      size: 10.5pt         # 五号
      indent: 4chars
      dot_leader: true
      spacing: { before: 6pt, after: 0pt, line: 1.0 }

# ===== 标题（多级编号） =====
headings:
  - level: 1
    name: "一级标题"
    font: { east_asian: 黑体, western: Times New Roman }
    size: 16pt
    bold: true
    color: auto
    alignment: center
    numbering: "第%1章"
    numbering_font: { east_asian: 黑体 }   # 编号的字体（可与标题字体不同）
    spacing: { before: 17pt, after: 16.5pt, line: 1.5 }
  - level: 2
    name: "二级标题"
    font: { east_asian: 黑体, western: Arial }
    size: 14pt
    bold: true
    color: auto
    numbering: "%1.%2"
    spacing: { before: 13pt, after: 13pt, line: 1.3 }
  - level: 3
    name: "三级标题"
    font: { east_asian: 黑体, western: Times New Roman }
    size: 13pt
    bold: true
    color: auto
    numbering: "%1.%2.%3"
    spacing: { before: 13pt, after: 13pt, line: 1.3 }
  - level: 4
    name: "四级标题"
    font: { east_asian: 黑体, western: Arial }
    size: 12pt
    bold: true
    color: auto
    numbering: "%1.%2.%3.%4"
    spacing: { before: 14pt, after: 14.5pt, line: 1.25 }

# ===== 正文 =====
body:
  font: { east_asian: 宋体, western: Times }
  size: 12pt
  color: auto
  alignment: justify
  first_line_indent: 2chars
  spacing: { before: 0pt, after: 0pt, line: 20pt }

# ===== 图表题注 =====
figures:
  caption:
    font: { east_asian: 宋体, western: Times New Roman }
    size: 10.5pt
    bold: true
    color: auto
    alignment: center
    numbering: "图%1.%2"    # 按章编号
    numbering_separator: "  "
    position: below
    spacing: { before: 6pt, after: 12pt, line: 1.0 }
  note:
    font: { east_asian: 宋体, western: Times New Roman }
    size: 9pt
    color: auto
    alignment: justify
    first_line_indent: 2chars
    spacing: { before: 0pt, after: 0pt, line: 20pt }

tables:
  caption:
    font: { east_asian: 黑体, western: Times New Roman }
    size: 10.5pt
    bold: true
    color: auto
    alignment: center
    numbering: "表%1.%2"
    numbering_separator: "  "
    position: above         # 表题在表上方
    spacing: { before: 6pt, after: 6pt, line: 1.0 }
  content:
    font: { east_asian: 宋体, western: Times New Roman }
    size: 10.5pt
    color: auto
  note:
    font: { east_asian: 宋体, western: Times New Roman }
    size: 9pt
    color: auto
  # 三线表边框
  borders:
    top: { style: single, width: 1.5pt, color: "000000" }
    bottom: { style: single, width: 1.5pt, color: "000000" }
    header_bottom: { style: single, width: 0.75pt, color: "000000" }
    left: none
    right: none
    inside_h: none
    inside_v: none

# ===== 公式 =====
equations:
  font: { western: Times New Roman }
  size: 12pt
  numbering: "(%1.%2)"     # 按章编号
  numbering_position: right

# ===== 参考文献 =====
references:
  title:
    font: { east_asian: 黑体 }
    size: 16pt             # 三号
    bold: true
    alignment: center
    spacing: { before: 18pt, after: 18pt, line: 1.5 }
  entry:
    font: { east_asian: 宋体, western: Times New Roman }
    size: 10.5pt
    color: auto
    alignment: justify
    hanging_indent: 2chars
    line_spacing: 16pt     # 固定行距
    spacing: { before: 0pt, after: 0pt }
  citation:
    format: "%n"           # 上标引用 [1], [2]...
    bracket: square        # square=[1], round=(1)
    superscript: true

# ===== 脚注 =====
footnotes:
  font: { east_asian: 宋体, western: Times New Roman }
  size: 9pt
  color: auto
  alignment: justify
  spacing: { before: 0pt, after: 0pt, line: 1.0 }

# ===== 附录 =====
appendix:
  title:
    font: { east_asian: 黑体 }
    size: 16pt
    bold: true
    alignment: center
    spacing: { before: 18pt, after: 18pt, line: 1.5 }
  content:
    font: { east_asian: 宋体, western: Times New Roman }
    size: 12pt

# ===== 致谢 =====
acknowledgments:
  title:
    font: { east_asian: 黑体 }
    size: 16pt
    bold: true
    alignment: center
    spacing: { before: 18pt, after: 18pt, line: 1.5 }
  content:
    font: { east_asian: 宋体 }
    size: 12pt            # 小四
    alignment: justify
    first_line_indent: 2chars
    line_spacing: 16pt    # 固定值

# ===== 学术成果 =====
achievements:
  title:
    font: { east_asian: 黑体 }
    size: 16pt
    bold: true
    alignment: center
    spacing: { before: 18pt, after: 18pt, line: 1.5 }
  entry:
    font: { east_asian: 宋体, western: Times New Roman }
    size: 10.5pt

# ===== 分节页眉/页脚 =====
sections:
  - id: cover
    name: "封面与声明"
    header: none
    footer: none
    first_page_different: false

  - id: abstract
    name: "中英文摘要"
    header: none
    footer:
      page_number:
        format: upperRoman      # I, II, III...
        start: 1
        position: center
        font: { western: Times New Roman }

  - id: toc
    name: "目录"
    header:
      text: "目  录"
      font: { east_asian: 宋体, western: Times New Roman }
      size: 10.5pt
      alignment: center
      bottom_border: true       # 页眉下划线 0.5pt
    footer:
      page_number:
        format: upperRoman
        position: center
        continuation: true      # 续前节页码

  - id: chapters
    name: "正文各章"
    header:
      text: dynamic             # 动态 = 跟随当前章标题
      font: { east_asian: 宋体, western: Times New Roman }
      size: 10.5pt
      alignment: center
      bottom_border: true
    footer:
      page_number:
        format: decimal         # 1, 2, 3...
        start: 1                # 正文重新编号
        position: center

  - id: references
    name: "参考文献"
    header:
      text: "参考文献"
    footer:
      page_number:
        format: decimal
        continuation: true

  - id: appendix
    name: "附录"
    header:
      text: "附录"

  - id: achievements
    name: "学术成果"
    header:
      text: "在学期间学术论文和科研成果目录"

  - id: acknowledgments
    name: "致谢"
    header:
      text: "致  谢"
```

## 架构设计

### Formatter 基类

```python
class Formatter(ABC):
    """格式化器基类 — 所有格式模块的抽象接口"""

    @abstractmethod
    def extract(self, document: DocxDocument) -> dict:
        """从模板文档中提取格式规则，返回 YAML 片段字典"""
        ...

    @abstractmethod
    def apply(self, document: DocxDocument, config: dict) -> None:
        """将配置中的规则应用到目标文档"""
        ...

    @property
    @abstractmethod
    def config_key(self) -> str:
        """YAML 中的顶级 key 名称，如 'headings', 'page'"""
        ...
```

### 引擎流程

```
extract 命令:
  模板.docx → python-docx读取 → [Page Extractor]
                               → [Defaults Extractor]
                               → [Headings Extractor]
                               → [Body Extractor]
                               → ... 每个 Formatter.extract()
                               → 合并 → YAML 文件

apply 命令:
  YAML 配置 → Engine 解析 → 论文.docx 读入
           → [Page Formatter.apply()]
           → [Defaults Formatter.apply()]
           → [Sections Formatter.apply()]  ← ★ 先分节
           → [Headings Formatter.apply()]
           → [Body Formatter.apply()]
           → [Figures Formatter.apply()]
           → [Tables Formatter.apply()]
           → [References Formatter.apply()]
           → ... 按优先级依次应用
           → 保存 → 输出.docx
```

### Formatter 执行顺序（关键！）

有些格式相互依赖，应用顺序不能乱：

1. **Page** — 页面大小/边距（最先设置）
2. **Defaults** — 文档级默认字体
3. **Sections** — 分节 + 页眉页脚（必须在内容之前，因为后续内容可能依赖分节）
4. **Headings** — 标题样式 + 多级编号
5. **Body** — 正文段落样式
6. **Cover** — 封面页内容
7. **Abstract** — 摘要页内容
8. **TOC** — 目录样式
9. **Figures** — 图题注
10. **Tables** — 表题注 + 三线表
11. **Equations** — 公式编号
12. **References** — 参考文献 + 上标引用
13. **Footnotes** — 脚注
14. **Appendix** — 附录
15. **Achievements** — 学术成果
16. **Acknowledgments** — 致谢

### 单位换算模块 (units.py)

```
用户输入         内部 DXA         内部 EMU
---------       ---------        ---------
cm         →    * 567           * 360000
mm         →    * 56.7          * 36000
pt         →    * 20            * 12700
inch       →    * 1440          * 914400
chars      →    pt * 20 * N     (N = 字符数 * 当前字号pt)
```

## 数据流

```
┌──────────────┐     extract      ┌──────────────┐
│  模板 .docx  │ ───────────────→ │  YAML 配置    │
│  (学校模板)  │                  │  (格式规则)   │
└──────────────┘                  └──────┬───────┘
                                         │
                              ┌──────────┘
                              │ 手动编辑/分享
                              ▼
                        ┌──────────────┐
                        │  YAML 配置    │
                        │  (任意学校)   │
                        └──────┬───────┘
                               │ apply
┌──────────────┐               ▼
│  论文 .docx  │ ───→ ┌──────────────┐ ───→ ┌──────────────┐
│  (用户论文)  │      │   引擎        │       │  输出 .docx  │
└──────────────┘      │  Engine()     │       │  (格式化后)  │
                      └──────────────┘       └──────────────┘
```

## 扩展方式

新增格式元素只需三步（不影响已有功能）：

1. **YAML 中添加新配置段**
2. **创建 `formatters/xxx.py`**，继承 `Formatter` 基类
3. **在 `formatters/__init__.py` 中注册**到 formatter 列表

引擎自动发现并调用。已有 formatter 无需修改。

## 边界情况与处理策略

| 场景 | 策略 |
|------|------|
| 论文缺少某级标题（如无 H4） | 跳过该级，不影响其他 |
| 模板缺少某些格式定义 | extract 时用警告标记 + 国内通用默认值 |
| YAML 字段缺失 | 使用内置默认值（国内通用标准） |
| 论文中有图片但模板没定义图片格式 | 保留原始格式，输出 warning |
| 模板中检测到非论文格式（如 PPT 样式） | 过滤，只导出相关样式 |
| 中文/英文混排字体 | 分别设置 `east_asian` 和 `western` |
| 分节后页码续前 vs 重新开始 | `start` + `continuation` 两个参数覆盖 |

## 不做什么（v1.0 范围外）

- 不修改论文的文字内容（只改格式）
- 不自动生成目录内容（Word 打开后 F9 刷新即可）
- 不支持 .doc 旧格式（需先用 LibreOffice 转 .docx）
- 不做 Web GUI（CLI 优先，GUI 后续考虑）
- 不做实时协作编辑
