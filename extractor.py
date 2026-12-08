"""Word 文档 SQL / 命令行脚本核心提取引擎。"""

from __future__ import annotations

import os
import re
import textwrap
import time
import unicodedata
from dataclasses import dataclass, field
from typing import Any, Callable, List, Optional, Tuple

from docx import Document
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph


TEACHING_MODES = ("full", "commands_only", "exercise")
TEACHING_MODE_LABELS = {
    "full": "完整版",
    "commands_only": "纯命令版",
    "exercise": "练习填空版",
}
TEACHING_MODE_FILE_SUFFIX = {
    "full": "",
    "commands_only": "_纯命令",
    "exercise": "_练习版",
}


@dataclass
class ExtractOptions:
    """提取配置项。"""

    comment_prefix: str = "-- "
    include_h1_banner: bool = True
    include_chinese_heading: bool = True
    include_number_prefix: bool = False
    include_paren_number: bool = False
    only_1x1_table: bool = True
    clean_nbsp: bool = True
    normalize_quotes: bool = False
    h1_min_pt: float = 17.0
    h1_max_pt: float = 22.0
    output_ext: str = ".sql"
    teaching_mode: str = "full"
    append_mode_suffix: bool = True
    skip_empty_sections: bool = True
    include_header: bool = True
    strip_prompts: bool = False
    normalize_inline_dividers: bool = True
    line_ending: str = "\n"
    banner_width: int = 74


@dataclass
class ExtractStats:
    """单文件提取统计信息。"""

    banner_count: int = 0
    heading_count: int = 0
    sub_heading_count: int = 0
    code_block_count: int = 0
    total_lines: int = 0
    elapsed_ms: float = 0.0


@dataclass
class ExtractResult:
    """单文件提取结果。"""

    source_path: str
    lines: List[str] = field(default_factory=list)
    stats: ExtractStats = field(default_factory=ExtractStats)
    error: Optional[str] = None

    @property
    def ok(self) -> bool:
        return self.error is None

    @property
    def content(self) -> str:
        return "".join(self.lines)


def get_font_size(paragraph: Paragraph) -> Optional[float]:
    """获取段落字号（磅值），优先读取 run 字号，其次回退到段落样式字号。"""
    for run in paragraph.runs:
        if run.font.size:
            return float(run.font.size.pt)
    if paragraph.style and paragraph.style.font and paragraph.style.font.size:
        return float(paragraph.style.font.size.pt)
    return None


def is_chinese_heading(text: str) -> bool:
    """判断是否为中文序号格式（如：一、二、三、）。"""
    return bool(re.match(r"^[一二三四五六七八九十百零]+、", text.strip()))


def has_number_prefix(text: str, include_paren: bool = False) -> bool:
    """判断是否以数字标号开头（如 1、 / 1. / (1) / （1））。"""
    text_stripped = text.strip()
    patterns = [r"^\d+[、.]"]
    if include_paren:
        patterns.extend([r"^\(\d+\)", r"^（\d+）"])
    return any(re.match(p, text_stripped) for p in patterns)


_IPV4_RE = re.compile(r"\b(?:(?:25[0-5]|2[0-4]\d|[01]?\d\d?)\.){3}(?:25[0-5]|2[0-4]\d|[01]?\d\d?)\b")
_IDENTIFIED_BY_RE = re.compile(r"(identified\s+by\s+)(['\"]?)([^'\"\s;]+)\2", re.IGNORECASE)
_KV_PWD_RE = re.compile(r"((?:password|passwd|pwd)\s*=\s*)(['\"]?)([^'\"\s;,]+)\2", re.IGNORECASE)
_CLI_PWD_RE = re.compile(r"(--password(?:=|\s+))(['\"]?)([^'\"\s;]+)\2", re.IGNORECASE)
_PORT_RE = re.compile(r"((?:port)\s*=\s*)(\d{2,5})\b", re.IGNORECASE)


def _mask_exercise_line(line: str) -> str:
    """练习填空版：将非回环 IP、常见密码及端口配置替换为教学占位符。"""

    def _replace_ip(match: re.Match[str]) -> str:
        ip = match.group(0)
        if ip in ("127.0.0.1", "0.0.0.0"):
            return ip
        return "<IP地址>"

    masked = _IPV4_RE.sub(_replace_ip, line)
    masked = _IDENTIFIED_BY_RE.sub(r"\1\2<密码>\2", masked)
    masked = _KV_PWD_RE.sub(r"\1\2<密码>\2", masked)
    masked = _CLI_PWD_RE.sub(r"\1\2<密码>\2", masked)
    masked = _PORT_RE.sub(r"\1<端口>", masked)
    return masked


_PROMPT_BRACKET_RE = re.compile(r"^(\[[^\]\s]+@[^\]]+\][#$])(?:\s+(.*))?$")
_PROMPT_SIMPLE_RE = re.compile(r"^([A-Za-z0-9_.-]+(?:=#|=>|[#>]))(?:\s+(.*))?$")
_INLINE_DIVIDER_RE = re.compile(r"^-{4,}\s*(.*?)\s*-{4,}$")


@dataclass
class _SubSection:
    kind: str  # "cn" | "num"
    title: str
    blocks: List[List[str]] = field(default_factory=list)


@dataclass
class _Section:
    title: Optional[str]
    entries: List[Any] = field(default_factory=list)  # _SubSection | List[str]


def _display_width(text: str) -> int:
    """计算字符串在等宽终端中的显示宽度（中文/全角字符计 2，其余计 1）。"""
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text)


def _norm_comment_prefix(prefix: str) -> str:
    """规范化注释前缀，非空时保证末尾带一个空格。"""
    stripped = prefix.rstrip()
    return f"{stripped} " if stripped else ""


def _format_banner(title: str, prefix: str, width: int) -> List[str]:
    """生成中英文等宽对齐且带注释前缀的大标题横幅。"""
    p = _norm_comment_prefix(prefix)
    title_w = _display_width(title)
    inner_w = max(width, title_w + 4)
    bar = f"{p}{'=' * inner_w}"
    left_pad = (inner_w - title_w) // 2
    title_line = f"{p}{' ' * left_pad}{title}"
    return [bar, title_line, bar]


def _clean_code_line(line: str, options: ExtractOptions) -> str:
    """清理从 Word 表格中提取出的常见隐形字符问题。"""
    if options.clean_nbsp:
        line = line.replace("\xa0", " ").replace("\u200b", "")
    if options.normalize_quotes:
        line = (
            line.replace("\u201c", '"')
            .replace("\u201d", '"')
            .replace("\u2018", "'")
            .replace("\u2019", "'")
        )
    return line.rstrip()


def _format_code_line(line: str, options: ExtractOptions, prefix: str) -> Optional[str]:
    """对单行代码进行提示符处理、手写分隔线规整与练习模式脱敏。"""
    stripped = line.strip()
    if not stripped:
        return None

    if options.normalize_inline_dividers:
        div_m = _INLINE_DIVIDER_RE.match(stripped)
        if div_m:
            inner = div_m.group(1).strip()
            return f"{prefix}--- {inner} ---" if inner else f"{prefix}{'-' * 40}"

    processed = line
    for prompt_re in (_PROMPT_BRACKET_RE, _PROMPT_SIMPLE_RE):
        pm = prompt_re.match(processed)
        if pm:
            prompt_part = pm.group(1)
            rest = (pm.group(2) or "").lstrip()
            if options.strip_prompts:
                processed = rest
            else:
                processed = f"{prompt_part} {rest}" if rest else prompt_part
            break

    if not processed.strip():
        return None

    if options.teaching_mode == "commands_only" and processed.strip().startswith(("--", "#", "//")):
        return None

    if options.teaching_mode == "exercise":
        processed = _mask_exercise_line(processed)

    return processed.rstrip()


def _extract_cell_block(cells: List[str], options: ExtractOptions, prefix: str) -> List[str]:
    """提取并格式化一个表格代码块，去除公共缩进。"""
    cleaned_chunks: List[str] = []
    for cell_text in cells:
        if not cell_text.strip():
            continue
        raw_lines = [_clean_code_line(ln, options) for ln in cell_text.splitlines()]
        dedented = textwrap.dedent("\n".join(raw_lines)).splitlines()
        cleaned_chunks.extend(dedented)

    block_lines: List[str] = []
    for ln in cleaned_chunks:
        formatted = _format_code_line(ln, options, prefix)
        if formatted is not None:
            block_lines.append(formatted)
    return block_lines


def _build_header_lines(
    docx_path: str,
    mode: str,
    prefix: str,
    stats: ExtractStats,
    sections: List[_Section],
    width: int,
) -> List[str]:
    """生成脚本顶部文件头与章节目录。"""
    mode_label = TEACHING_MODE_LABELS.get(mode, mode)
    named_titles = [s.title for s in sections if s.title]
    meta_lines = [
        f"来源文档 : {os.path.basename(docx_path)}",
        f"教学模式 : {mode_label}",
        f"内容概览 : {stats.banner_count} 个实验章节 | {stats.heading_count} 个小节 | {stats.code_block_count} 个代码块",
    ]
    max_w = max([width] + [_display_width(m) for m in meta_lines])
    bar = f"{prefix}{'=' * max_w}"
    out = [f"{bar}\n"]
    for m in meta_lines:
        out.append(f"{prefix}{m}\n")
    if named_titles:
        out.append(f"{prefix}章节目录 :\n")
        for idx, title in enumerate(named_titles, 1):
            out.append(f"{prefix}  {idx}. {title}\n")
    out.append(f"{bar}\n")
    return out


def _append_blank_lines(out: List[str], count: int) -> None:
    """确保输出列表末尾恰好有指定数量的空行（非空内容之后）。"""
    if not out:
        return
    trailing_blanks = 0
    for item in reversed(out):
        if item == "\n":
            trailing_blanks += 1
        else:
            break
    while trailing_blanks < count:
        out.append("\n")
        trailing_blanks += 1


def extract_scripts_from_docx(
    docx_path: str, options: Optional[ExtractOptions] = None
) -> ExtractResult:
    """从 Word 文档中提取脚本和标题，返回结构化结果。"""
    opts = options or ExtractOptions()
    t0 = time.perf_counter()

    if not os.path.exists(docx_path):
        return ExtractResult(source_path=docx_path, error=f"文件不存在: {docx_path}")

    try:
        doc = Document(docx_path)
    except Exception as exc:
        return ExtractResult(source_path=docx_path, error=f"无法打开 Word 文档: {exc}")

    stats = ExtractStats()
    prefix = _norm_comment_prefix(opts.comment_prefix)
    mode = opts.teaching_mode if opts.teaching_mode in TEACHING_MODES else "full"
    # 确保传给 _format_code_line 的 teaching_mode 为规范值
    effective_opts = ExtractOptions(
        comment_prefix=opts.comment_prefix,
        include_h1_banner=opts.include_h1_banner,
        include_chinese_heading=opts.include_chinese_heading,
        include_number_prefix=opts.include_number_prefix,
        include_paren_number=opts.include_paren_number,
        only_1x1_table=opts.only_1x1_table,
        clean_nbsp=opts.clean_nbsp,
        normalize_quotes=opts.normalize_quotes,
        h1_min_pt=opts.h1_min_pt,
        h1_max_pt=opts.h1_max_pt,
        output_ext=opts.output_ext,
        teaching_mode=mode,
        append_mode_suffix=opts.append_mode_suffix,
        skip_empty_sections=opts.skip_empty_sections,
        include_header=opts.include_header,
        strip_prompts=opts.strip_prompts,
        normalize_inline_dividers=opts.normalize_inline_dividers,
        line_ending=opts.line_ending,
        banner_width=opts.banner_width,
    )

    sections: List[_Section] = [_Section(title=None)]
    current_sub: Optional[_SubSection] = None

    try:
        for element in doc.element.body:
            if isinstance(element, CT_P):
                if mode == "commands_only":
                    continue

                para = Paragraph(element, doc)
                text = para.text.strip()
                if not text:
                    continue

                font_size = get_font_size(para)
                style_name = (para.style.name or "").lower() if para.style else ""
                is_h1_size = (
                    font_size is not None and opts.h1_min_pt <= font_size <= opts.h1_max_pt
                )
                is_h1_style = style_name in ("heading 1", "标题 1")

                if opts.include_h1_banner and (is_h1_size or is_h1_style):
                    sections.append(_Section(title=text))
                    current_sub = None

                elif opts.include_chinese_heading and is_chinese_heading(text):
                    sub = _SubSection(kind="cn", title=text)
                    sections[-1].entries.append(sub)
                    current_sub = sub

                elif opts.include_number_prefix and has_number_prefix(
                    text, include_paren=opts.include_paren_number
                ):
                    sub = _SubSection(kind="num", title=text)
                    sections[-1].entries.append(sub)
                    current_sub = sub

            elif isinstance(element, CT_Tbl):
                table = Table(element, doc)
                row_count = len(table.rows)
                col_count = len(table.columns)

                if opts.only_1x1_table:
                    if not (row_count == 1 and col_count == 1):
                        continue
                    cells = [table.cell(0, 0).text]
                else:
                    if col_count != 1:
                        continue
                    cells = [row.cells[0].text for row in table.rows]

                block_lines = _extract_cell_block(cells, effective_opts, prefix)
                if block_lines:
                    if current_sub is not None:
                        current_sub.blocks.append(block_lines)
                    else:
                        sections[-1].entries.append(block_lines)

    except Exception as exc:
        return ExtractResult(source_path=docx_path, error=f"解析文档失败: {exc}")

    # 第一阶段过滤：按需跳过无任何代码块的空小节与空大标题
    if opts.skip_empty_sections and mode != "commands_only":
        filtered_sections: List[_Section] = []
        for sec in sections:
            kept_entries: List[Any] = []
            for entry in sec.entries:
                if isinstance(entry, _SubSection):
                    if entry.blocks:
                        kept_entries.append(entry)
                elif entry:
                    kept_entries.append(entry)
            if kept_entries:
                filtered_sections.append(_Section(title=sec.title, entries=kept_entries))
        sections = filtered_sections
    else:
        # 即使保留空标题，也要去掉最开头无标题且无内容的占位 section
        sections = [s for s in sections if s.title is not None or s.entries]

    # 统计指标
    for sec in sections:
        if sec.title is not None:
            stats.banner_count += 1
        for entry in sec.entries:
            if isinstance(entry, _SubSection):
                if entry.kind == "cn":
                    stats.heading_count += 1
                else:
                    stats.sub_heading_count += 1
                stats.code_block_count += len(entry.blocks)
            else:
                stats.code_block_count += 1

    # 第二阶段渲染：上疏下密排版
    output_lines: List[str] = []
    if opts.include_header and mode != "commands_only" and (sections or stats.code_block_count > 0):
        output_lines.extend(
            _build_header_lines(docx_path, mode, prefix, stats, sections, opts.banner_width)
        )

    for sec_idx, sec in enumerate(sections):
        if sec.title is not None:
            if output_lines:
                _append_blank_lines(output_lines, 1 if (sec_idx == 0 and opts.include_header) else 2)
            for b_line in _format_banner(sec.title, opts.comment_prefix, opts.banner_width):
                output_lines.append(f"{b_line}\n")
            if sec.entries:
                output_lines.append("\n")

        for entry_idx, entry in enumerate(sec.entries):
            if isinstance(entry, _SubSection):
                if output_lines and not (sec.title is not None and entry_idx == 0):
                    _append_blank_lines(output_lines, 1)
                if entry.kind == "cn":
                    output_lines.append(f"{prefix}[{entry.title}]\n")
                else:
                    output_lines.append(f"{prefix}  {entry.title}\n")
                # 标题紧贴首个代码块；多代码块之间保留 1 个空行
                for blk_idx, blk in enumerate(entry.blocks):
                    if blk_idx > 0:
                        output_lines.append("\n")
                    for ln in blk:
                        output_lines.append(f"{ln}\n")
            else:
                if output_lines and not (sec.title is not None and entry_idx == 0):
                    _append_blank_lines(output_lines, 1)
                for ln in entry:
                    output_lines.append(f"{ln}\n")

    # 清理末尾多余空行，确保文件仅以单个换行符结束
    while output_lines and output_lines[-1] == "\n":
        output_lines.pop()

    stats.total_lines = len(output_lines)
    stats.elapsed_ms = (time.perf_counter() - t0) * 1000.0
    return ExtractResult(source_path=docx_path, lines=output_lines, stats=stats)


def save_extract_result(
    result: ExtractResult,
    output_dir: Optional[str] = None,
    output_ext: str = ".sql",
    filename_suffix: str = "",
    line_ending: str = "\n",
    output_path_override: Optional[str] = None,
) -> str:
    """将提取结果写入目标脚本文件并返回输出路径。"""
    if output_path_override:
        output_path = output_path_override
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    else:
        ext = output_ext if output_ext.startswith(".") else f".{output_ext}"
        base_name = os.path.splitext(os.path.basename(result.source_path))[0]
        target_dir = output_dir or os.path.dirname(os.path.abspath(result.source_path))
        os.makedirs(target_dir, exist_ok=True)
        output_path = os.path.join(target_dir, f"{base_name}{filename_suffix}{ext}")

    with open(output_path, "w", encoding="utf-8", newline=line_ending) as f:
        f.writelines(result.lines)
    return output_path


def scan_docx_files(directory: str, recursive: bool = False) -> List[str]:
    """扫描目录下的 .docx 文件（自动排除 ~$ 临时文件）。"""
    found: List[str] = []
    if recursive:
        for root, _, files in os.walk(directory):
            for name in sorted(files):
                if name.lower().endswith(".docx") and not name.startswith("~$"):
                    found.append(os.path.join(root, name))
    else:
        for name in sorted(os.listdir(directory)):
            full = os.path.join(directory, name)
            if (
                os.path.isfile(full)
                and name.lower().endswith(".docx")
                and not name.startswith("~$")
            ):
                found.append(full)
    return found


def _resolve_unique_output_path(
    source_path: str,
    output_dir: Optional[str],
    output_ext: str,
    filename_suffix: str,
    used_paths: set[str],
) -> str:
    """生成不与同批次已有输出冲突的目标文件路径。"""
    ext = output_ext if output_ext.startswith(".") else f".{output_ext}"
    base_name = os.path.splitext(os.path.basename(source_path))[0]
    target_dir = output_dir or os.path.dirname(os.path.abspath(source_path))
    candidate = os.path.join(target_dir, f"{base_name}{filename_suffix}{ext}")
    norm_key = os.path.normcase(os.path.abspath(candidate))
    idx = 2
    while norm_key in used_paths:
        candidate = os.path.join(target_dir, f"{base_name}{filename_suffix}_{idx}{ext}")
        norm_key = os.path.normcase(os.path.abspath(candidate))
        idx += 1
    used_paths.add(norm_key)
    return candidate


def batch_extract(
    docx_paths: List[str],
    output_dir: Optional[str] = None,
    options: Optional[ExtractOptions] = None,
    on_progress: Optional[Callable[[int, int, str, ExtractResult, Optional[str]], None]] = None,
) -> List[tuple[ExtractResult, Optional[str]]]:
    """批量提取并保存脚本文件，支持进度回调。"""
    opts = options or ExtractOptions()
    results: List[tuple[ExtractResult, Optional[str]]] = []
    total = len(docx_paths)
    used_paths: set[str] = set()

    suffix = ""
    if opts.append_mode_suffix:
        suffix = TEACHING_MODE_FILE_SUFFIX.get(opts.teaching_mode, "")

    for idx, path in enumerate(docx_paths, 1):
        res = extract_scripts_from_docx(path, opts)
        out_path: Optional[str] = None
        if res.ok:
            try:
                unique_target = _resolve_unique_output_path(
                    path, output_dir, opts.output_ext, suffix, used_paths
                )
                out_path = save_extract_result(
                    res,
                    output_dir=output_dir,
                    output_ext=opts.output_ext,
                    filename_suffix=suffix,
                    line_ending=opts.line_ending,
                    output_path_override=unique_target,
                )
            except Exception as exc:
                res.error = f"写入输出文件失败: {exc}"
        results.append((res, out_path))
        if on_progress:
            on_progress(idx, total, path, res, out_path)

    return results
