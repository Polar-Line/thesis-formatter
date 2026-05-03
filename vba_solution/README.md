# 论文格式化方案对比

## 方案一览

| 方案 | 文件 | 依赖 | 平台 | 能力 |
|------|------|------|------|------|
| **python-docx** (现有) | `thesis_formatter/` | python-docx, pyyaml | 跨平台 | 基础格式修改 |
| **VBA 宏** | `ThesisFormatter.bas` | Microsoft Word | Windows/Mac | 完整 Word API |
| **win32com** | `win32com_formatter.py` | pywin32, Word | Windows | 完整 Word API + Python |

## python-docx 方案（现有项目）

**优势**：
- 跨平台，不依赖 Word 安装
- 可以作为独立工具分发
- 适合简单的格式修改（字体、字号、缩进、对齐）

**限制**：
- 不能操作域代码（目录 TOC 需要手动更新）
- 跨文档复制图片需要手动处理 XML relationship
- 样式继承处理不完整
- 不能处理公式、复杂的脚注域
- 部分 Word 特性（如 `*Chars` 缩进单位）需要深入 XML 层处理

## VBA 宏方案

**优势**：
- 直接在 Word 中运行，完整访问 Word 对象模型
- 能自动更新目录域
- 能正确复制封面页（含图片、表格、格式）
- 能处理样式继承、分节符、页眉页脚
- 无需额外安装任何依赖

**使用方法**：
1. 打开 Word
2. 按 `Alt+F11` 打开 VBA 编辑器
3. 文件 → 导入文件 → 选择 `ThesisFormatter.bas`
4. 关闭 VBA 编辑器
5. 打开你的论文
6. 按 `Alt+F8` → 选择 `Main_FormatThesis` 或 `Main_FormatWithTemplate`
7. 运行

## win32com 方案

**优势**：
- Python 生态 + Word 完整 API 的结合
- 能自动更新目录域
- 能正确复制封面页
- 可以集成到现有 Python 项目中

**限制**：
- 仅 Windows 平台
- 需要安装 Microsoft Word
- 需要安装 pywin32: `pip install pywin32`

**使用方法**：
```bash
pip install pywin32
python win32com_formatter.py 论文.docx --template 模板.docx --cover-page 1,2 -o 输出.docx
```

## 推荐方案

| 场景 | 推荐方案 |
|------|---------|
| 需要跨平台、不依赖 Word | python-docx（现有项目） |
| 需要最完整的格式控制 | **VBA 宏** |
| Python 项目集成 + Windows 环境 | win32com |

## 技术细节：为什么 python-docx 有局限？

python-docx 直接操作 .docx 的 XML 结构（OOXML），而 Word 的对象模型（COM/VBA）提供了更高层的抽象。

例如，复制一个包含图片的段落：
- **VBA**: `range.Copy` → `targetRange.Paste` （一行代码）
- **python-docx**: 需要深拷贝 XML 元素、查找所有 `a:blip` 引用、从源文档获取图片 blob、在目标文档创建新 relationship、更新 rId 引用（约 50 行代码）

又如，更新目录：
- **VBA**: `field.Update` （一行代码）
- **python-docx**: 不支持（需要用户在 Word 中手动按 F9）
