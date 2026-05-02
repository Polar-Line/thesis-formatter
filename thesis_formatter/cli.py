# thesis_formatter/cli.py
"""CLI 入口 — argparse 命令分发"""

import argparse
import io
import sys
from pathlib import Path

# Wrap stdout to avoid UnicodeEncodeError on Windows GBK consoles
if sys.stdout.encoding.lower() in ("gbk", "cp936", "cp950", "cp932"):
    sys.stdout = io.TextIOWrapper(
        sys.stdout.buffer, encoding="utf-8", errors="replace"
    )

from thesis_formatter.engine import Engine
from thesis_formatter.extractor import Extractor


def main(argv: list[str] | None = None):
    parser = argparse.ArgumentParser(
        prog="thesis-fmt",
        description="毕业论文格式自动调整工具"
    )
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

    # validate
    p_validate = subparsers.add_parser("validate", help="验证配置完整性")
    p_validate.add_argument("config", type=str, help="格式配置 YAML 路径")

    args = parser.parse_args(argv)

    if args.command == "extract":
        extractor = Extractor(args.template)
        extractor.save(args.output)
        print(f"格式规则已提取到: {args.output}")

    elif args.command == "apply":
        engine = Engine(args.config)
        engine.apply(args.thesis, args.output)
        print(f"格式化完成: {args.output}")

    elif args.command == "format":
        extractor = Extractor(args.template)
        config_path = Path(args.template).stem + "_config.yaml"
        extractor.save(str(config_path))
        engine = Engine(str(config_path))
        engine.apply(args.thesis, args.output)
        print(f"格式化完成: {args.output}")

    elif args.command == "validate":
        engine = Engine(args.config)
        warnings = engine.validate_config()
        if warnings:
            print("⚠ 配置警告:")
            for w in warnings:
                print(f"  - {w}")
        else:
            print("✓ 配置验证通过")

    else:
        parser.print_help()
        sys.exit(1)
