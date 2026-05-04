# thesis_formatter/cli.py
"""CLI 入口 — argparse 命令分发"""

import argparse
import io
import logging
import sys
from pathlib import Path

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
    # Wrap stdout to avoid UnicodeEncodeError on Windows GBK consoles
    if sys.stdout.encoding and sys.stdout.encoding.lower() in ("gbk", "cp936", "cp950", "cp932"):
        sys.stdout = io.TextIOWrapper(
            sys.stdout.buffer, encoding="utf-8", errors="replace"
        )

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
    p_apply.add_argument("--dry-run", action="store_true", help="预览变更而不实际写入输出文件")

    # format (一步到位)
    p_format = subparsers.add_parser("format", help="从模板提取 + 应用到论文（一步到位）")
    p_format.add_argument("thesis", type=str, help="论文 .docx 路径")
    p_format.add_argument("--template", "-t", type=str, required=True, help="学校模板 .docx 路径")
    p_format.add_argument("-o", "--output", type=str, default="formatted.docx", help="输出路径")
    p_format.add_argument("--cover-page", type=str, default=None,
                          help="封面页码（如 1 或 1,2,3），省略则交互式询问")
    p_format.add_argument("--dry-run", action="store_true", help="预览变更而不实际写入输出文件")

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
        dry_run = getattr(args, "dry_run", False)
        if dry_run:
            print(f"[试运行] 正在分析: {thesis.name}")
            engine = Engine(str(config))
            summary = engine.dry_run(str(thesis))
            _print_summary(summary)
        else:
            print(f"正在格式化: {thesis.name}")
            engine = Engine(str(config))
            engine.apply(str(thesis), args.output)
            print(f"格式化完成: {args.output}")

    elif args.command == "format":
        thesis = _check_file(args.thesis, "论文文件")
        template = _check_file(args.template, "模板文件")
        dry_run = getattr(args, "dry_run", False)
        print(f"正在从模板提取格式规则: {template.name}")
        config_path = template.stem + "_config.yaml"
        extractor = Extractor(str(template))
        extractor.save(config_path)

        cover_pages = None
        if args.cover_page is not None:
            cover_pages = _parse_cover_pages(args.cover_page)
        else:
            cover_pages = _ask_cover_pages(template.name)

        if dry_run:
            print(f"[试运行] 正在分析: {thesis.name}")
            engine = Engine(config_path)
            summary = engine.dry_run(str(thesis),
                                     cover_pages=cover_pages,
                                     template_path=str(template))
            _print_summary(summary)
        else:
            print(f"正在格式化: {thesis.name}")
            engine = Engine(config_path)
            engine.apply(str(thesis), args.output,
                         cover_pages=cover_pages, template_path=str(template))
            print(f"格式化完成: {args.output}")

    elif args.command == "validate":
        config = _check_file(args.config, "配置文件")
        engine = Engine(str(config))
        errors, warnings = engine.validate_config()
        if errors:
            print("配置错误 (ERROR):")
            for e in errors:
                print(f"  ❌ {e}")
        if warnings:
            print("配置警告 (WARNING):")
            for w in warnings:
                print(f"  ⚠️  {w}")
        if not errors and not warnings:
            print("✅ 配置验证通过")

    else:
        parser.print_help()
        sys.exit(1)


def _print_summary(summary: dict) -> None:
    """打印 --dry-run 摘要"""
    print()
    print("=" * 50)
    print("  试运行摘要")
    print("=" * 50)
    print(f"  总段落数:      {summary.get('total_paragraphs', '?')}")
    print(f"  识别章节数:    {summary.get('chapter_count', '?')}")
    print(f"  将插入分节符:  {summary.get('section_breaks', '?')}")
    print(f"  将插入封面页:  {'是' if summary.get('cover_pages') else '否'}")
    print(f"  配置警告:      {len(summary.get('config_warnings', []))} 条")
    print("-" * 50)
    print("  未写入任何文件（--dry-run 模式）")
    print("=" * 50)
