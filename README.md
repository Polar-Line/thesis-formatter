# 毕业论文格式自动调整工具

一个通用的 Word 毕业论文格式调整工具。上传学校格式模板 `.docx`，自动提取格式规则，然后应用到你的论文上。

**支持：** 郑大、北大、清华、浙大……任何使用 Word 样式驱动的 `.docx` 模板。

---

## 安装

```bash
# 进入项目目录
cd "论文格式调整项目"

# 安装（开发模式）
pip install -e ".[dev]"
```

依赖：Python 3.10+、python-docx、PyYAML

---

## 快速开始

### 1. 从学校模板提取格式规则

```bash
thesis-fmt extract 学校模板.docx -o 学校格式.yaml
```

这条命令会扫描模板中的样式定义，生成一份 YAML 配置文件。

### 2. 应用到你的论文

```bash
thesis-fmt apply 我的论文.docx -c 学校格式.yaml -o 格式化后论文.docx
```

### 3. 一步到位（提取 + 应用）

```bash
thesis-fmt format 我的论文.docx --template 学校模板.docx
```

---

## 命令参考

### `extract` — 提取格式规则

```bash
thesis-fmt extract <模板.docx> [-o 输出.yaml]
```

| 参数 | 说明 |
|------|------|
| `template` | 学校提供的格式模板 .docx 文件 |
| `-o, --output` | 输出的 YAML 配置文件路径（默认 `config.yaml`） |

### `apply` — 应用格式规则

```bash
thesis-fmt apply <论文.docx> -c <配置.yaml> [-o 输出.docx]
```

| 参数 | 说明 |
|------|------|
| `thesis` | 你的论文 .docx 文件 |
| `-c, --config` | 格式配置文件（**必填**） |
| `-o, --output` | 输出文件路径（默认 `formatted.docx`） |

### `format` — 一键格式化

```bash
thesis-fmt format <论文.docx> --template <模板.docx> [-o 输出.docx]
```

提取 + 应用一步完成。临时配置文件以模板文件名命名。

### `validate` — 验证配置完整性

```bash
thesis-fmt validate <配置.yaml>
```

检查配置文件是否包含必要项（page、defaults、body）。

---

## 已有预设配置

项目自带 **郑州大学** 的预设配置，郑大同学可直接使用：

```bash
thesis-fmt apply 我的论文.docx -c configs/zhengzhou_university.yaml -o 完成.docx
```

其他学校的同学先用 `extract` 从自己学校模板生成配置。

---

## YAML 配置文件结构

生成的 YAML 文件包含以下配置段：

| 配置段 | 控制内容 |
|--------|----------|
| `page` | 纸张大小(A4)、页边距、装订线 |
| `defaults` | 文档默认字体(宋体/Times New Roman)和字号 |
| `sections` | 分节、每节页眉文字、页码格式(罗马/阿拉伯) |
| `headings` | 1-9级标题的字体、字号、加粗、编号格式 |
| `body` | 正文段落样式、首行缩进、行距 |
| `abstract` | 中英文摘要和关键词格式 |
| `cover` | 封面页(中/英)和声明页 |
| `toc` | 目录各级缩进和前导点 |
| `figures` | 图题注格式 |
| `tables` | 表题注格式 + 三线表边框 |
| `equations` | 公式编号格式 |
| `references` | 参考文献格式和引用标记 |
| `footnotes` | 脚注格式 |
| `misc` | 附录、致谢、学术成果标题页 |

手动编辑 YAML 文件可以微调任何格式参数。支持的单位：`cm`、`mm`、`pt`、`chars`（字符数）。

---

## 示例：用郑大模板格式化论文

```bash
# 如果是郑大学生，直接用预设配置
thesis-fmt apply 我的毕业论文.docx -c configs/zhengzhou_university.yaml -o 毕业论文_格式化.docx

# 执行输出：
# 格式化完成: 毕业论文_格式化.docx
```

```bash
# 如果换了学校，先提取
thesis-fmt extract 北大模板.docx -o peking.yaml

# 检查提取结果
thesis-fmt validate peking.yaml
# 输出：✓ 配置验证通过

# 然后应用
thesis-fmt apply 我的论文.docx -c peking.yaml -o 完成.docx
```

---

## 注意事项

1. **模板必须使用 Word 样式**（Heading 1/2/3、"正文" 等），而非手动选中文字改字号。国内高校模板绝大多数都符合。
2. **不修改论文文字内容**，只改格式。
3. **不支持 `.doc` 旧格式**，需先用 Word 或 LibreOffice 另存为 `.docx`。
4. **目录刷新**：Word 打开输出文件后，右键目录 → "更新域"（或按 F9）刷新页码。
5. **输出的 `.docx` 用 Word 或 WPS 打开检查**，不同软件渲染可能略有差异。

---

## 其他学校的同学怎么用？

1. 找学校官网下载毕业论文格式模板 `.docx`
2. `thesis-fmt extract 你的学校模板.docx -o my_school.yaml`
3. （可选）打开 `my_school.yaml` 检查/微调格式参数
4. `thesis-fmt apply 你的论文.docx -c my_school.yaml`
5. 完成！

---

## 常见问题

**Q: extract 提取的 YAML 是空的或内容很少？**

模板可能没有使用 Word 样式系统。检查模板中是否使用了"标题1""标题2"等样式（而非手动设置字体字号）。

**Q: apply 后论文里的图片丢了？**

不会。工具只修改样式定义和段落格式，不动图片、表格内容、文字内容。

**Q: 支持数学公式吗？**

公式编号格式在配置中定义，但公式本身的排版（Mathtype/OMML）保持不变。

**Q: 提取出来的 YAML 能分享给同学吗？**

可以！同一个学校的同学共用一份 YAML 配置即可，不用每个人都跑 extract。

---

## 项目结构

```
thesis_formatter/
├── cli.py              # 命令行入口
├── engine.py           # 核心引擎
├── extractor.py        # 模板格式提取
├── units.py            # 单位换算
└── formatters/         # 14 个格式模块（可扩展）
    ├── base.py         #   插件基类
    ├── page.py         #   页面设置
    ├── defaults.py     #   默认字体
    ├── sections.py     #   分节/页眉/页码
    ├── headings.py     #   标题/多级编号
    ├── body.py         #   正文
    ├── abstract.py     #   摘要
    ├── cover.py        #   封面
    ├── toc.py          #   目录
    ├── figures.py      #   图题注
    ├── tables.py       #   三线表
    ├── equations.py    #   公式
    ├── references.py   #   参考文献
    ├── footnotes.py    #   脚注
    └── misc.py         #   附录/致谢
```
