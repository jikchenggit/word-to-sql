"""Word -> SQL 教学脚本提取器统一入口（默认启动原生 Windows GUI，支持 --cli 命令行批量模式）。"""

from __future__ import annotations

import argparse
import os
import sys

from extractor import TEACHING_MODES, ExtractOptions, batch_extract, scan_docx_files
from version import __version__


def run_cli(
    directory: str,
    output_dir: str | None,
    recursive: bool,
    comment_prefix: str,
    teaching_mode: str,
    *,
    skip_empty_sections: bool = True,
    strip_prompts: bool = False,
    include_header: bool = True,
    line_ending: str = "\n",
) -> int:
    """命令行批量处理模式。"""
    docx_files = scan_docx_files(directory, recursive=recursive)
    if not docx_files:
        print(f"❌ 目录下未找到 .docx 文件: {directory}")
        return 1

    print(f"\n📁 扫描目录: {os.path.abspath(directory)}")
    print(f"📁 找到 {len(docx_files)} 个 Word 文档:")
    for f in docx_files:
        print(f"  - {os.path.basename(f)}")

    print(f"\n🔧 开始提取 (模式: {teaching_mode})...\n")
    opts = ExtractOptions(
        comment_prefix=comment_prefix,
        teaching_mode=teaching_mode,
        skip_empty_sections=skip_empty_sections,
        strip_prompts=strip_prompts,
        include_header=include_header,
        line_ending=line_ending,
    )

    def on_progress(idx, total, path, res, out_path):
        name = os.path.basename(path)
        if res.ok:
            print(
                f"[{idx}/{total}] ✓ {name} -> {os.path.basename(out_path or '')} "
                f"(共 {res.stats.total_lines} 行, {res.stats.code_block_count} 个代码块, {res.stats.elapsed_ms:.0f}ms)"
            )
        else:
            print(f"[{idx}/{total}] ❌ {name} - {res.error}")

    results = batch_extract(docx_files, output_dir=output_dir, options=opts, on_progress=on_progress)
    ok_cnt = sum(1 for r, _ in results if r.ok)
    fail_cnt = len(results) - ok_cnt

    print("\n" + "=" * 60)
    print(f"✅ 处理完成！成功: {ok_cnt} 个，失败: {fail_cnt} 个")
    print("=" * 60)
    return 0 if fail_cnt == 0 else 2


def main() -> int:
    parser = argparse.ArgumentParser(description="从 Word (.docx) 教学文档中提取 SQL / 命令行脚本")
    parser.add_argument("--version", action="version", version=f"WordToSQL v{__version__}")
    parser.add_argument("--cli", action="store_true", help="以命令行模式运行（不启动图形界面）")
    parser.add_argument("-d", "--dir", default=os.getcwd(), help="要扫描的目录（默认当前目录）")
    parser.add_argument("-o", "--output", default=None, help="输出目录（默认与原文档同目录）")
    parser.add_argument("-r", "--recursive", action="store_true", help="递归扫描子目录")
    parser.add_argument("--prefix", default="-- ", help="标题注释前缀（默认 '-- '）")
    parser.add_argument(
        "--mode",
        choices=list(TEACHING_MODES),
        default="full",
        help="教学模式：full(完整版) / commands_only(纯命令版) / exercise(练习填空版)",
    )
    parser.add_argument("--keep-empty", action="store_true", help="保留无命令的空章节标题")
    parser.add_argument("--strip-prompts", action="store_true", help="去除终端提示符（如 root# / [user@host]$ / test=#）")
    parser.add_argument("--no-header", action="store_true", help="不生成脚本顶部文件头与章节目录")
    parser.add_argument("--crlf", action="store_true", help="使用 Windows CRLF 换行符输出（默认 Linux LF）")
    args = parser.parse_args()

    if args.cli:
        return run_cli(
            args.dir,
            args.output,
            args.recursive,
            args.prefix,
            args.mode,
            skip_empty_sections=not args.keep_empty,
            strip_prompts=args.strip_prompts,
            include_header=not args.no_header,
            line_ending="\r\n" if args.crlf else "\n",
        )

    from gui import launch_gui

    launch_gui()
    return 0


if __name__ == "__main__":
    sys.exit(main())
