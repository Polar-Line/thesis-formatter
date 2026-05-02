# Thesis Formatter

毕业论文格式自动调整工具。上传**学校论文格式模板** + **你的论文初稿**，自动输出符合格式要求的论文终稿。

## 安装

```bash
pip install -e ".[dev]"
```

依赖：Python 3.10+ / python-docx / PyYAML

## 快速开始

```bash
# 第一步：从学校模板提取格式规则
thesis-fmt extract 学校模板.docx -o 学校格式.yaml

# 第二步：应用到你的论文
thesis-fmt apply 我的论文.docx -c 学校格式.yaml -o 论文完成版.docx

# 或者一步到位
thesis-fmt format 我的论文.docx --template 学校模板.docx -o 论文完成版.docx
```

## 命令

| 命令 | 说明 |
|------|------|
| `thesis-fmt extract <模板.docx> [-o 配置.yaml]` | 从学校模板提取格式规则 |
| `thesis-fmt apply <论文.docx> -c <配置.yaml> [-o 输出.docx]` | 应用格式到论文 |
| `thesis-fmt format <论文.docx> --template <模板.docx> [-o 输出.docx]` | 一键格式化 |
| `thesis-fmt validate <配置.yaml>` | 验证配置文件 |

## 做了什么

- **自动识别段落类型**：章标题、节标题、正文、参考文献、摘要、目录、图表题注等
- **应用对应格式**：字体、字号、加粗、对齐、缩进、行距
- **按章分节**：每章自动插入分节符，页眉跟随章标题
- **大纲级别**：自动设置，Word 中右键目录 → 更新域即可生成目录
- **三线表**：自动设置表格边框

## 配置示例

```yaml
page:
  size: A4
  margins: { top: 2.54cm, bottom: 2.54cm, left: 3.18cm, right: 3.18cm }
headings:
  - level: 1
    font: { east_asian: 黑体 }
    size: 16pt; bold: true; alignment: center
    numbering: "第%1章"
  - level: 2
    font: { east_asian: 黑体 }
    size: 14pt; bold: true; alignment: left
    numbering: "%1.%2"
body:
  font: { east_asian: 宋体, western: Times }
  size: 12pt; first_line_indent: 2chars
references:
  entry: { size: 10.5pt, hanging_indent: 2chars }
```

完整配置参见 `configs/example_config.yaml`。

## 注意事项

- 学校模板必须使用 Word 样式（标题 1/2/3 等），国内高校模板普遍符合
- 只改格式，不改文字内容
- 不支持 `.doc` 旧格式，需先另存为 `.docx`
- 用 Word 打开输出文件后，右键目录 → 更新域（F9）刷新页码
- 提取的 YAML 可以分享给同校同学，不用每人跑一次 extract

## 项目结构

```
thesis_formatter/
├── cli.py              # 命令行入口
├── engine.py           # 核心引擎（分节+页眉+段落格式）
├── extractor.py        # 模板格式提取
├── classifier.py       # 段落智能分类
├── units.py            # 单位换算
└── formatters/         # 14 个格式插件
    ├── page.py         # 页面/边距
    ├── defaults.py     # 默认字体
    ├── sections.py     # 分节/页眉/页码
    ├── headings.py     # 标题+编号
    ├── body.py         # 正文
    ├── figures.py      # 图题注
    ├── tables.py       # 三线表
    ├── references.py   # 参考文献
    ├── toc.py          # 目录
    ├── abstract.py     # 摘要
    ├── cover.py        # 封面
    ├── equations.py    # 公式
    ├── footnotes.py    # 脚注
    └── misc.py         # 附录/致谢
```
