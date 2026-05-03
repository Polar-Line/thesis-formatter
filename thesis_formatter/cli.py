# thesis_formatter/cli.py
"""CLI 入口 — argparse 命令分发"""

import argparse
import io
import logging
import sys
from pathlib import Path

# Wrap stdout to avoid UnicodeEncodeError on Windows GBK consoles
if sys.stdout.encoding and sys.stdout.encoding.lower() in ("gbk", "cp936", "cp950", "cp932"):
    sys.stdout = io.TextIOWrapper(
        sys.stdout.buffer, encoding="utf-8", errors="replace"
    )

from thesis_formatter.engine import Engine
from thesis_formatter.extractor import Extractor

logger = logging.getLogger("thesis_formatter")


def _check_file(path: str, label: str) -> Path:
    """检查文件是否存在且为 .docx"""
    p = Path(path)
    if not p.exists():
        print(f"错误: {label}不存在: {path}", file=sys.stderr)
        sys.exit(1)
    if p.suffix.lower() != ".docx":
        print(f"错误: {label}必须是 .docx 格式，当前: {p.suffix}", file=sys.stderr)
        sys.exit(1)
    return p


def _parse_cover_pages(value: str) -> list[int] | None:
    """解析封面页码参数。支持 '1' 或 '1,2,3'，返回 None 表示跳过。"""
    value = value.strip()
    if not value or value in ("无", "no", "none", "0"):
        return None
    try:
        pages = [int(x.strip()) for x in value.split(",") if x.strip()]
        return pages if pages else None
    except ValueError:
        print(f"错误: 页码格式不正确: '{value}'，应为数字，多页用逗号分隔", file=sys.stderr)
        sys.exit(1)


def _ask_cover_pages(template_name: str) -> list[int] | None:
    """交互式询问封面页码。"""
    try:
        answer = input(f"模板 {template_name} 中的封面页是第几页？(输入页码如 1 或 1,2,3，输入 '无' 跳过): ").strip()
    except (EOFError, KeyboardInterrupt):
        return None
    return _parse_cover_pages(answer)


def main(argv: list[str] | None = None):
    parser = argparse.ArgumentParser(
        prog="thesis-fmt",
        description="毕业论文格式自动调整工具"
    )
    parser.add_argument("-v", "--verbose", action="store_true", help="显示详细日志")
    subparsers = parser.add_subparsers(dest="command", required=True)

    # extract
    p_extract = subparsers.add_parser("extract", help="从模板 .docx 提取格式规则 → YAML")
    p_extract.add_argument("template", type=str, help="学校模板 .docx 路径")
    p_extract.add_argument("-o", "--output", type=str, default="config.yaml", help="输出 YAML 路径")

    # apply
    p_apply = subparsers.add_parser("apply", help="应用格式规则到论文 .docx")
    p_apply.add_argument("thesis", type=str, help="论文 .docx 路径")
    p_apply.add_argument("-c", "--config", type=str, required=True, help="格式配置 YAML 路径")
    p_apply.add_argument("-o", "--output", type=str, default="formatted.docx", help="输出路径")

    # format (一步到位)
    p_format = subparsers.add_parser("format", help="从模板提取 + 应用到论文（一步到位）")
    p_format.add_argument("thesis", type=str, help="论文 .docx 路径")
    p_format.add_argument("--template", "-t", type=str, required=True, help="学校模板 .docx 路径")
    p_format.add_argument("-o", "--output", type=str, default="formatted.docx", help="输出路径")
    p_format.add_argument("--cover-page", type=str, default=None,
                          help="封面页码（如 1 或 1,2,3），省略则交互式询问")

    # validate
    p_validate = subparsers.add_parser("validate", help="验证配置完整性")
    p_validate.add_argument("config", type=str, help="格式配置 YAML 路径")

    args = parser.parse_args(argv)

    # 配置日志
    level = logging.DEBUG if args.verbose else logging.WARNING
    logging.basicConfig(level=level, format="%(levelname)s: %(message)s")

    if args.command == "extract":
        template = _check_file(args.template, "模板文件")
        print(f"正在从模板提取格式规则: {template.name}")
        extractor = Extractor(str(template))
        extractor.save(args.output)
        print(f"格式规则已提取到: {args.output}")

    elif args.command == "apply":
        thesis = _check_file(args.thesis, "论文文件")
        config = _check_file(args.config, "配置文件")
        print(f"正在格式化: {thesis.name}")
        engine = Engine(str(config))
        engine.apply(str(thesis), args.output)
        print(f"格式化完成: {args.output}")

    elif args.command == "format":
        thesis = _check_file(args.thesis, "论文文件")
        template = _check_file(args.template, "模板文件")
        print(f"正在从模板提取格式规则: {template.name}")
        config_path = template.stem + "_config.yaml"
        extractor = Extractor(str(template))
        extractor.save(config_path)

        # 封面页处理
        cover_pages = None
        if args.cover_page is not None:
            cover_pages = _parse_cover_pages(args.cover_page)
        else:
            cover_pages = _ask_cover_pages(template.name)

        print(f"正在格式化: {thesis.name}")
        engine = Engine(config_path)
        engine.apply(str(thesis), args.output,
                     cover_pages=cover_pages, template_path=str(template))
        print(f"格式化完成: {args.output}")

    elif args.command == "validate":
        config = _check_file(args.config, "配置文件")
        engine = Engine(str(config))
        warnings = engine.validate_config()
        if warnings:
            print("配置警告:")
            for w in warnings:
                print(f"  - {w}")
        else:
            print("配置验证通过")

    else:
        parser.print_help()
        sys.exit(1)
