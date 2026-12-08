"""Word -> SQL 教学脚本提取器：基于 Stitch 设计稿的原生 Windows 桌面 UI。"""

from __future__ import annotations

import ctypes
from dataclasses import asdict
import json
import os
import re
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Dict, List, Optional, Tuple

from extractor import (
    TEACHING_MODE_FILE_SUFFIX,
    TEACHING_MODE_LABELS,
    ExtractOptions,
    ExtractResult,
    batch_extract,
    extract_scripts_from_docx,
    scan_docx_files,
)
from version import __version__
from win_dnd import enable_file_drop

# Stitch 设计系统配色令牌
COLORS = {
    "bg": "#F7F9FC",
    "card": "#FFFFFF",
    "surface_low": "#F2F4F7",
    "surface_container": "#ECEEF1",
    "border": "#C1C6D4",
    "border_soft": "#E0E3E6",
    "text": "#191C1E",
    "muted": "#414752",
    "primary": "#0067C0",
    "primary_hover": "#004F96",
    "primary_badge_bg": "#D5E3FF",
    "primary_badge_fg": "#004787",
    "success_dot": "#007650",
    "success_badge_bg": "#D7F9E9",
    "success_badge_fg": "#005236",
    "error": "#BA1A1A",
    "error_badge_bg": "#FFDAD6",
    "error_badge_fg": "#93000A",
    "code_bg": "#111C2D",
    "code_fg": "#EFF1F4",
    "code_gutter_fg": "#717783",
    "code_comment": "#4EDEA3",
    "code_section": "#7DD3FC",
    "code_keyword": "#A6C8FF",
    "code_string": "#76FFC2",
    "code_placeholder_bg": "#3B2430",
    "code_placeholder_fg": "#FFDAD6",
    "search_match_bg": "#4B421B",
    "search_current_bg": "#9A6700",
}


def _default_settings_path() -> str:
    """返回用户配置持久化文件路径。"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "WordToSQL", "settings.json")

SQL_KEYWORDS_RE = re.compile(
    r"\b(SELECT|FROM|WHERE|INSERT|INTO|VALUES|UPDATE|SET|DELETE|CREATE|DROP|ALTER|TABLE|"
    r"INDEX|VIEW|DATABASE|SCHEMA|GRANT|REVOKE|COMMIT|ROLLBACK|BEGIN|END|EXEC|EXECUTE|"
    r"JOIN|LEFT|RIGHT|INNER|OUTER|ON|GROUP|BY|ORDER|HAVING|LIMIT|AS|AND|OR|NOT|NULL|"
    r"PRIMARY|KEY|FOREIGN|USER|IDENTIFIED|TABLESPACE|SHOW|DESCRIBE|DESC|USE|EXIT|QUIT|SU)\b",
    re.IGNORECASE,
)
STRING_RE = re.compile(r"('[^']*'|\"[^\"]*\")")
PLACEHOLDER_RE = re.compile(r"<(?:IP地址|密码|端口)>")


def _enable_windows_dpi_awareness() -> None:
    """开启 Windows 高 DPI 感知，避免界面在高分屏下模糊。"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _make_button(
    parent: tk.Widget,
    text: str,
    command,
    *,
    variant: str = "outline",
    padx: int = 12,
    pady: int = 4,
    font_size: int = 9,
    width: Optional[int] = None,
) -> tk.Button:
    """创建符合 Stitch 风格的扁平按钮并绑定悬停态。"""
    if variant == "primary":
        bg = COLORS["primary"]
        fg = "#FFFFFF"
        hover_bg = COLORS["primary_hover"]
        border_w = 0
        highlight = COLORS["primary"]
    elif variant == "ghost_danger":
        bg = COLORS["card"]
        fg = COLORS["muted"]
        hover_bg = COLORS["error_badge_bg"]
        border_w = 0
        highlight = COLORS["card"]
    else:
        bg = COLORS["card"]
        fg = COLORS["text"]
        hover_bg = COLORS["surface_container"]
        border_w = 1
        highlight = COLORS["border"]

    btn = tk.Button(
        parent,
        text=text,
        command=command,
        font=("Microsoft YaHei UI", font_size, "bold" if variant == "primary" else "normal"),
        bg=bg,
        fg=fg,
        activebackground=hover_bg,
        activeforeground=fg if variant != "ghost_danger" else COLORS["error"],
        relief=tk.FLAT,
        bd=0,
        highlightthickness=border_w,
        highlightbackground=highlight,
        highlightcolor=COLORS["primary"],
        cursor="hand2",
        padx=padx,
        pady=pady,
    )
    if width is not None:
        btn.configure(width=width)

    def _on_enter(_e: object) -> None:
        if str(btn.cget("state")) != "disabled":
            btn.configure(bg=hover_bg)
            if variant == "ghost_danger":
                btn.configure(fg=COLORS["error"])

    def _on_leave(_e: object) -> None:
        btn.configure(bg=bg)
        if variant == "ghost_danger":
            btn.configure(fg=fg)

    btn.bind("<Enter>", _on_enter)
    btn.bind("<Leave>", _on_leave)
    return btn


class WordToSqlApp:
    """原生 Windows 桌面应用主窗口（Stitch 设计实现）。"""

    def __init__(
        self,
        root: tk.Tk,
        *,
        settings_path: Optional[str] = None,
        auto_load_cwd: bool = True,
    ) -> None:
        self.root = root
        self.root.title(f"Word → SQL 教学脚本提取器 v{__version__}")
        self._dpi_scale = max(1.0, float(self.root.winfo_fpixels("1i")) / 96.0)
        self._settings_path = settings_path or _default_settings_path()

        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        target_w = min(self._s(1240), int(screen_w * 0.92))
        target_h = min(self._s(820), int(screen_h * 0.88))
        pos_x = max(0, (screen_w - target_w) // 2)
        pos_y = max(0, (screen_h - target_h) // 2)
        self.root.geometry(f"{target_w}x{target_h}+{pos_x}+{pos_y}")
        self.root.minsize(
            min(self._s(960), int(screen_w * 0.80)),
            min(self._s(660), int(screen_h * 0.82)),
        )
        self.root.configure(bg=COLORS["bg"])

        self.files: List[str] = []
        self._file_keys: Dict[str, str] = {}
        self.results: Dict[str, ExtractResult] = {}
        self._preview_cache: Dict[Tuple[Any, ...], ExtractResult] = {}
        self._preview_seq = 0
        self.exported_files: set[str] = set()
        self.current_file: Optional[str] = None
        self._busy = False
        self._copy_reset_after_id: Optional[str] = None
        self._search_matches: List[Tuple[str, str]] = []
        self._search_index: int = -1

        # 配置变量
        self.var_comment_prefix = tk.StringVar(value="-- ")
        self.var_output_ext = tk.StringVar(value=".sql")
        self.var_output_dir = tk.StringVar(value="")
        self.var_teaching_mode = tk.StringVar(value="full")
        self.var_include_h1 = tk.BooleanVar(value=True)
        self.var_include_cn = tk.BooleanVar(value=True)
        self.var_include_num = tk.BooleanVar(value=False)
        self.var_include_paren = tk.BooleanVar(value=False)
        self.var_only_1x1 = tk.BooleanVar(value=True)
        self.var_clean_nbsp = tk.BooleanVar(value=True)
        self.var_norm_quotes = tk.BooleanVar(value=False)
        self.var_recursive = tk.BooleanVar(value=False)
        self.var_skip_empty = tk.BooleanVar(value=True)
        self.var_strip_prompts = tk.BooleanVar(value=False)
        self.var_include_header = tk.BooleanVar(value=True)
        self.var_search = tk.StringVar(value="")
        self.var_search_count = tk.StringVar(value="0/0")
        self.var_status = tk.StringVar(value="就绪 · 已启用原生拖拽支持 · 当前模式：完整版")
        self.var_doc_summary = tk.StringVar(value="共 0 个文档 · 已导出 0 个")

        self.mode_buttons: Dict[str, tk.Button] = {}
        self.metric_labels: Dict[str, tk.Label] = {}

        self._load_settings()
        self._setup_styles()
        self._build_ui()
        self._update_mode_buttons()
        self._bind_shortcuts()
        self._dnd_enabled = enable_file_drop(self.root, self._on_files_dropped)
        if auto_load_cwd:
            self._auto_load_cwd()

    def _s(self, px: int) -> int:
        """按当前 Windows DPI 比例缩放像素尺寸。"""
        return max(1, int(round(px * self._dpi_scale)))

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        for theme in ("vista", "xpnative", "clam"):
            if theme in style.theme_names():
                style.theme_use(theme)
                break

        base_font = ("Microsoft YaHei UI", 9)

        style.configure(".", font=base_font, background=COLORS["bg"], foreground=COLORS["text"])
        style.configure("Card.TCheckbutton", background=COLORS["card"], foreground=COLORS["text"])
        style.configure(
            "Stitch.Treeview",
            rowheight=self._s(26),
            font=base_font,
            background=COLORS["card"],
            fieldbackground=COLORS["card"],
            foreground=COLORS["text"],
            borderwidth=0,
        )
        style.configure(
            "Stitch.Treeview.Heading",
            font=("Microsoft YaHei UI", 8, "bold"),
            background=COLORS["surface_low"],
            foreground=COLORS["muted"],
            relief="flat",
        )
        style.map(
            "Stitch.Treeview",
            background=[("selected", COLORS["primary_badge_bg"])],
            foreground=[("selected", COLORS["primary_badge_fg"])],
        )

    def _build_ui(self) -> None:
        # 1. 顶部应用栏（自适应高度，不固定写死像素）
        header = tk.Frame(self.root, bg=COLORS["card"])
        header.pack(side=tk.TOP, fill=tk.X)

        tk.Frame(self.root, bg=COLORS["border"], height=1).pack(side=tk.TOP, fill=tk.X)

        left_hdr = tk.Frame(header, bg=COLORS["card"])
        left_hdr.pack(side=tk.LEFT, padx=14, pady=8)

        emblem = tk.Label(
            left_hdr,
            text="SQL",
            font=("Consolas", 10, "bold"),
            bg=COLORS["primary"],
            fg="#FFFFFF",
            width=4,
            pady=5,
        )
        emblem.pack(side=tk.LEFT, padx=(0, 10))

        title_box = tk.Frame(left_hdr, bg=COLORS["card"])
        title_box.pack(side=tk.LEFT)
        tk.Label(
            title_box,
            text="Word → SQL 教学脚本提取器",
            font=("Microsoft YaHei UI", 11, "bold"),
            bg=COLORS["card"],
            fg=COLORS["text"],
        ).pack(anchor=tk.W)
        tk.Label(
            title_box,
            text="从 Word 教学实验手册一键提取标题注释与表格命令",
            font=("Microsoft YaHei UI", 8),
            bg=COLORS["card"],
            fg=COLORS["muted"],
        ).pack(anchor=tk.W)

        right_hdr = tk.Frame(header, bg=COLORS["card"])
        right_hdr.pack(side=tk.RIGHT, padx=14, pady=8)

        _make_button(right_hdr, "＋ 添加 Word 文件", self.add_files, variant="outline", padx=10).pack(
            side=tk.LEFT, padx=3
        )
        _make_button(right_hdr, "📁 扫描文件夹", self.scan_folder, variant="outline", padx=10).pack(
            side=tk.LEFT, padx=3
        )
        self.btn_export_all = _make_button(
            right_hdr, "⚡ 批量导出全部", self.export_all, variant="primary", padx=12
        )
        self.btn_export_all.pack(side=tk.LEFT, padx=(4, 0))

        # 2. 底部状态栏（先于主工作区 pack 到 BOTTOM，确保永不被挤出窗口）
        self.status_bar = tk.Frame(self.root, bg=COLORS["card"])
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        tk.Frame(self.root, bg=COLORS["border"], height=1).pack(side=tk.BOTTOM, fill=tk.X)

        left_st = tk.Frame(self.status_bar, bg=COLORS["card"])
        left_st.pack(side=tk.LEFT, padx=14, pady=5)
        tk.Label(
            left_st, text="●", font=("Microsoft YaHei UI", 8), bg=COLORS["card"], fg=COLORS["success_dot"]
        ).pack(side=tk.LEFT, padx=(0, 6))
        tk.Label(
            left_st,
            textvariable=self.var_status,
            font=("Microsoft YaHei UI", 8),
            bg=COLORS["card"],
            fg=COLORS["muted"],
        ).pack(side=tk.LEFT)

        right_st = tk.Frame(self.status_bar, bg=COLORS["card"])
        right_st.pack(side=tk.RIGHT, padx=14, pady=5)
        self.progress = ttk.Progressbar(right_st, mode="determinate", length=self._s(130))
        self.progress.pack(side=tk.LEFT, padx=(0, 10))
        tk.Label(
            right_st,
            textvariable=self.var_doc_summary,
            font=("Microsoft YaHei UI", 8),
            bg=COLORS["card"],
            fg=COLORS["muted"],
        ).pack(side=tk.LEFT)

        # 3. 主工作区（42% 左栏 / 58% 右栏）
        workspace = tk.Frame(self.root, bg=COLORS["bg"])
        workspace.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=12, pady=10)
        workspace.grid_columnconfigure(0, weight=42, uniform="split")
        workspace.grid_columnconfigure(1, weight=58, uniform="split")
        workspace.grid_rowconfigure(0, weight=1)

        self.left_panel = tk.Frame(workspace, bg=COLORS["bg"])
        self.left_panel.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        self.right_panel = tk.Frame(workspace, bg=COLORS["bg"])
        self.right_panel.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        self._build_left_panel(self.left_panel)
        self._build_right_panel(self.right_panel)

    def _build_left_panel(self, parent: tk.Frame) -> None:
        # Card 2: 教学模式与提取规则（先 pack 到 BOTTOM，保证设置项永远完整显示）
        self.opt_card = tk.Frame(
            parent, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1
        )
        self.opt_card.pack(side=tk.BOTTOM, fill=tk.X, pady=(8, 0))

        # Card 1: 文档队列 (.docx)（填充剩余垂直空间）
        file_card = tk.Frame(
            parent, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1
        )
        file_card.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        fc_hdr = tk.Frame(file_card, bg=COLORS["card"])
        fc_hdr.pack(fill=tk.X, padx=12, pady=(8, 6))
        tk.Label(
            fc_hdr,
            text="📄 文档队列 (.docx)",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=COLORS["card"],
            fg=COLORS["text"],
        ).pack(side=tk.LEFT)
        _make_button(fc_hdr, "清空", self.clear_files, variant="ghost_danger", padx=8, pady=2, font_size=8).pack(
            side=tk.RIGHT, padx=(4, 0)
        )
        _make_button(fc_hdr, "移除选中", self.remove_selected, variant="outline", padx=8, pady=2, font_size=8).pack(
            side=tk.RIGHT
        )

        # 虚线拖拽区
        self.drop_canvas = tk.Canvas(
            file_card,
            height=self._s(36),
            bg=COLORS["card"],
            highlightthickness=0,
            cursor="hand2",
        )
        self.drop_canvas.pack(fill=tk.X, padx=12, pady=(0, 6))
        self._drop_hover = False
        self.drop_canvas.bind("<Configure>", lambda _e: self._draw_drop_zone())
        self.drop_canvas.bind("<Enter>", lambda _e: self._set_drop_hover(True))
        self.drop_canvas.bind("<Leave>", lambda _e: self._set_drop_hover(False))
        self.drop_canvas.bind("<Button-1>", lambda _e: self.add_files())

        # 文档列表 Treeview
        tree_wrap = tk.Frame(
            file_card, bg=COLORS["card"], highlightbackground=COLORS["border_soft"], highlightthickness=1
        )
        tree_wrap.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 10))

        columns = ("name", "status", "lines")
        self.tree = ttk.Treeview(
            tree_wrap, columns=columns, show="headings", selectmode="browse", style="Stitch.Treeview", height=4
        )
        self.tree.heading("name", text="文件名", anchor=tk.W)
        self.tree.heading("status", text="状态", anchor=tk.CENTER)
        self.tree.heading("lines", text="行数", anchor=tk.E)
        self.tree.column("name", width=self._s(200), anchor=tk.W)
        self.tree.column("status", width=self._s(64), anchor=tk.CENTER)
        self.tree.column("lines", width=self._s(60), anchor=tk.E)

        self.tree.tag_configure("exported", foreground=COLORS["success_badge_fg"])
        self.tree.tag_configure("failed", foreground=COLORS["error_badge_fg"])

        yscroll = ttk.Scrollbar(tree_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=yscroll.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        yscroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", self._on_select_file)

        opt_card = self.opt_card

        tk.Label(
            opt_card,
            text="⚙ 教学模式与提取规则",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=COLORS["card"],
            fg=COLORS["text"],
        ).pack(anchor=tk.W, padx=12, pady=(8, 6))

        # 3 选项分段式控制器
        seg_wrap = tk.Frame(opt_card, bg=COLORS["surface_container"], padx=3, pady=3)
        seg_wrap.pack(fill=tk.X, padx=12, pady=(0, 8))
        for col_idx, (mode_val, mode_text) in enumerate(
            (("full", "完整版"), ("commands_only", "纯命令版"), ("exercise", "练习填空版"))
        ):
            seg_wrap.grid_columnconfigure(col_idx, weight=1, uniform="seg")
            btn = tk.Button(
                seg_wrap,
                text=mode_text,
                relief=tk.FLAT,
                bd=0,
                cursor="hand2",
                font=("Microsoft YaHei UI", 9),
                pady=4,
                command=lambda m=mode_val: self._select_teaching_mode(m),
            )
            btn.grid(row=0, column=col_idx, sticky="ew", padx=1)
            self.mode_buttons[mode_val] = btn

        # 紧凑下拉框行：注释前缀 + 输出格式
        combo_row = tk.Frame(opt_card, bg=COLORS["card"])
        combo_row.pack(fill=tk.X, padx=12, pady=(0, 6))
        combo_row.grid_columnconfigure(0, weight=1, uniform="cmb")
        combo_row.grid_columnconfigure(1, weight=1, uniform="cmb")

        prefix_box = tk.Frame(
            combo_row, bg=COLORS["surface_low"], highlightbackground=COLORS["border"], highlightthickness=1
        )
        prefix_box.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        tk.Label(prefix_box, text="注释前缀", font=("Microsoft YaHei UI", 8), bg=COLORS["surface_low"], fg=COLORS["muted"]).pack(
            side=tk.LEFT, padx=(8, 4), pady=4
        )
        cmb_prefix = ttk.Combobox(
            prefix_box,
            textvariable=self.var_comment_prefix,
            values=["-- ", "--", "# ", "// "],
            width=6,
            state="readonly",
        )
        cmb_prefix.pack(side=tk.RIGHT, padx=(0, 6), pady=3)
        cmb_prefix.bind("<<ComboboxSelected>>", lambda _e: self._on_option_changed())

        ext_box = tk.Frame(
            combo_row, bg=COLORS["surface_low"], highlightbackground=COLORS["border"], highlightthickness=1
        )
        ext_box.grid(row=0, column=1, sticky="ew", padx=(4, 0))
        tk.Label(ext_box, text="输出格式", font=("Microsoft YaHei UI", 8), bg=COLORS["surface_low"], fg=COLORS["muted"]).pack(
            side=tk.LEFT, padx=(8, 4), pady=4
        )
        cmb_ext = ttk.Combobox(
            ext_box,
            textvariable=self.var_output_ext,
            values=[".sql", ".sh", ".txt"],
            width=6,
            state="readonly",
        )
        cmb_ext.pack(side=tk.RIGHT, padx=(0, 6), pady=3)
        cmb_ext.bind("<<ComboboxSelected>>", lambda _e: self._on_option_changed())

        # 双列规则复选框
        grid = tk.Frame(opt_card, bg=COLORS["card"])
        grid.pack(fill=tk.X, padx=12, pady=4)
        grid.grid_columnconfigure(0, weight=1)
        grid.grid_columnconfigure(1, weight=1)

        checks = [
            ("提取大标题分隔线", self.var_include_h1),
            ("跳过无命令空章节", self.var_skip_empty),
            ("提取中文序号", self.var_include_cn),
            ("去除终端提示符", self.var_strip_prompts),
            ("提取数字标号", self.var_include_num),
            ("生成文件头与目录", self.var_include_header),
            ("包含括号序号", self.var_include_paren),
            ("仅提取 1×1 代码表格", self.var_only_1x1),
            ("清理不可见空格", self.var_clean_nbsp),
            ("转换中文智能引号", self.var_norm_quotes),
            ("扫描含子目录", self.var_recursive),
        ]
        for idx, (label, var) in enumerate(checks):
            cb = ttk.Checkbutton(
                grid,
                text=label,
                variable=var,
                style="Card.TCheckbutton",
                command=self._on_option_changed,
            )
            cb.grid(row=idx // 2, column=idx % 2, sticky=tk.W, pady=2)

        # 输出目录行
        out_row = tk.Frame(opt_card, bg=COLORS["card"])
        out_row.pack(fill=tk.X, padx=12, pady=(6, 12))
        dir_box = tk.Frame(
            out_row, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1
        )
        dir_box.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))
        tk.Label(dir_box, text="📁", font=("Microsoft YaHei UI", 8), bg=COLORS["card"], fg=COLORS["muted"]).pack(
            side=tk.LEFT, padx=(6, 2)
        )
        ent_dir = tk.Entry(
            dir_box,
            textvariable=self.var_output_dir,
            font=("Consolas", 9),
            bg=COLORS["card"],
            fg=COLORS["text"],
            relief=tk.FLAT,
            bd=0,
        )
        ent_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 6), pady=5)
        _make_button(out_row, "选择", self.choose_output_dir, variant="outline", padx=10, pady=3, font_size=8).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        _make_button(out_row, "打开", self.open_output_dir, variant="outline", padx=10, pady=3, font_size=8).pack(
            side=tk.LEFT
        )

    def _build_right_panel(self, parent: tk.Frame) -> None:
        self.preview_card = tk.Frame(
            parent, bg=COLORS["card"], highlightbackground=COLORS["border"], highlightthickness=1
        )
        self.preview_card.pack(fill=tk.BOTH, expand=True)

        # 预览区顶部栏（拆为两行：第 1 行标题+操作按钮，第 2 行统计徽章，避免按钮被挤出边界）
        p_hdr_top = tk.Frame(self.preview_card, bg=COLORS["card"])
        p_hdr_top.pack(fill=tk.X, padx=12, pady=(10, 4))

        tk.Label(
            p_hdr_top,
            text="</> 实时脚本预览",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg=COLORS["card"],
            fg=COLORS["text"],
        ).pack(side=tk.LEFT)

        btn_box = tk.Frame(p_hdr_top, bg=COLORS["card"])
        btn_box.pack(side=tk.RIGHT)
        _make_button(btn_box, "🔍 查找", self.toggle_search_bar, variant="outline", padx=8, pady=2, font_size=8).pack(
            side=tk.LEFT, padx=3
        )
        _make_button(btn_box, "🔄 刷新", self.refresh_current_preview, variant="outline", padx=8, pady=2, font_size=8).pack(
            side=tk.LEFT, padx=3
        )
        self.btn_copy = _make_button(
            btn_box, "📋 复制全部", self.copy_preview, variant="outline", padx=8, pady=2, font_size=8
        )
        self.btn_copy.pack(side=tk.LEFT, padx=3)
        self.btn_save = _make_button(
            btn_box, "💾 另存为", self.save_current_as, variant="primary", padx=10, pady=3, font_size=8
        )
        self.btn_save.pack(side=tk.LEFT, padx=(3, 0))

        # 第 2 行：5 个指标徽章
        p_hdr_badges = tk.Frame(self.preview_card, bg=COLORS["card"])
        p_hdr_badges.pack(fill=tk.X, padx=12, pady=(0, 8))

        badge_specs = [
            ("banners", "大标题 0", COLORS["surface_container"], COLORS["muted"]),
            ("headings", "章节 0", COLORS["surface_container"], COLORS["muted"]),
            ("blocks", "代码块 0", COLORS["surface_container"], COLORS["muted"]),
            ("lines", "共 0 行", COLORS["primary_badge_bg"], COLORS["primary_badge_fg"]),
            ("ms", "0 ms", COLORS["success_badge_bg"], COLORS["success_badge_fg"]),
        ]
        for key, text, bg, fg in badge_specs:
            lbl = tk.Label(
                p_hdr_badges,
                text=text,
                font=("Microsoft YaHei UI", 8),
                bg=bg,
                fg=fg,
                padx=8,
                pady=2,
            )
            lbl.pack(side=tk.LEFT, padx=(0, 5))
            self.metric_labels[key] = lbl

        # 可折叠查找条（Ctrl+F 唤起）
        self.search_bar = tk.Frame(self.preview_card, bg=COLORS["surface_low"], padx=10, pady=5)
        tk.Label(
            self.search_bar,
            text="查找:",
            font=("Microsoft YaHei UI", 8),
            bg=COLORS["surface_low"],
            fg=COLORS["muted"],
        ).pack(side=tk.LEFT, padx=(0, 6))
        self.ent_search = tk.Entry(
            self.search_bar,
            textvariable=self.var_search,
            font=("Consolas", 9),
            bg=COLORS["card"],
            fg=COLORS["text"],
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground=COLORS["border"],
            width=26,
        )
        self.ent_search.pack(side=tk.LEFT, padx=(0, 6))
        self.ent_search.bind("<Return>", lambda _e: self.find_next())
        self.ent_search.bind("<Shift-Return>", lambda _e: self.find_prev())
        self.ent_search.bind("<Escape>", lambda _e: self.hide_search_bar())
        self.var_search.trace_add("write", lambda *_a: self._run_search())

        _make_button(self.search_bar, "上一个", self.find_prev, variant="outline", padx=6, pady=1, font_size=8).pack(
            side=tk.LEFT, padx=2
        )
        _make_button(self.search_bar, "下一个", self.find_next, variant="outline", padx=6, pady=1, font_size=8).pack(
            side=tk.LEFT, padx=2
        )
        tk.Label(
            self.search_bar,
            textvariable=self.var_search_count,
            font=("Microsoft YaHei UI", 8),
            bg=COLORS["surface_low"],
            fg=COLORS["muted"],
        ).pack(side=tk.LEFT, padx=(8, 0))
        _make_button(self.search_bar, "✕", self.hide_search_bar, variant="ghost_danger", padx=6, pady=1, font_size=8).pack(
            side=tk.RIGHT
        )

        # 深色代码编辑预览区（左侧同步行号 + 右侧高亮脚本）
        self.code_wrap = tk.Frame(self.preview_card, bg=COLORS["code_bg"])
        self.code_wrap.pack(fill=tk.BOTH, expand=True)
        self.code_wrap.grid_rowconfigure(0, weight=1)
        self.code_wrap.grid_columnconfigure(1, weight=1)

        self.txt_gutter = tk.Text(
            self.code_wrap,
            width=5,
            wrap=tk.NONE,
            font=("Consolas", 10),
            bg=COLORS["code_bg"],
            fg=COLORS["code_gutter_fg"],
            relief=tk.FLAT,
            padx=8,
            pady=10,
            state=tk.DISABLED,
            takefocus=0,
            cursor="arrow",
        )
        self.txt_gutter.tag_configure("right", justify="right")
        self.txt_gutter.grid(row=0, column=0, sticky="ns")

        self.txt_preview = tk.Text(
            self.code_wrap,
            wrap=tk.NONE,
            font=("Consolas", 10),
            bg=COLORS["code_bg"],
            fg=COLORS["code_fg"],
            insertbackground="#FFFFFF",
            selectbackground="#293A56",
            relief=tk.FLAT,
            padx=8,
            pady=10,
            undo=False,
        )
        ybar = ttk.Scrollbar(self.code_wrap, orient=tk.VERTICAL, command=self._on_scrollbar_y)
        xbar = ttk.Scrollbar(self.code_wrap, orient=tk.HORIZONTAL, command=self.txt_preview.xview)
        self.txt_preview.configure(yscrollcommand=lambda first, last: self._on_preview_yscroll(ybar, first, last))
        self.txt_preview.configure(xscrollcommand=xbar.set)

        self.txt_preview.grid(row=0, column=1, sticky="nsew")
        ybar.grid(row=0, column=2, sticky="ns")
        xbar.grid(row=1, column=0, columnspan=2, sticky="ew")

        self.txt_gutter.bind("<MouseWheel>", self._on_mousewheel)
        self.txt_preview.bind("<MouseWheel>", self._on_mousewheel)

        # 语法高亮标签
        self.txt_preview.tag_configure("banner", foreground=COLORS["code_gutter_fg"])
        self.txt_preview.tag_configure("comment", foreground=COLORS["code_comment"])
        self.txt_preview.tag_configure("section", foreground=COLORS["code_section"], font=("Consolas", 10, "bold"))
        self.txt_preview.tag_configure("keyword", foreground=COLORS["code_keyword"], font=("Consolas", 10, "bold"))
        self.txt_preview.tag_configure("string", foreground=COLORS["code_string"])
        self.txt_preview.tag_configure(
            "placeholder",
            foreground=COLORS["code_placeholder_fg"],
            background=COLORS["code_placeholder_bg"],
            font=("Consolas", 10, "bold"),
        )
        self.txt_preview.tag_configure("search_match", background=COLORS["search_match_bg"])
        self.txt_preview.tag_configure("search_current", background=COLORS["search_current_bg"], foreground="#FFFFFF")

        self._set_preview_text("-- 请在左侧选择、添加或拖拽一个 Word (.docx) 文档以查看提取结果。\n")

    def _on_scrollbar_y(self, *args: object) -> None:
        self.txt_preview.yview(*args)
        self.txt_gutter.yview(*args)

    def _on_preview_yscroll(self, ybar: ttk.Scrollbar, first: str, last: str) -> None:
        ybar.set(first, last)
        self.txt_gutter.yview_moveto(first)

    def _on_mousewheel(self, event: tk.Event) -> str:
        delta = -1 * int(event.delta / 120) if event.delta else 0
        if delta:
            self.txt_preview.yview_scroll(delta, "units")
            self.txt_gutter.yview_scroll(delta, "units")
        return "break"

    def _set_drop_hover(self, hovered: bool) -> None:
        self._drop_hover = hovered
        self._draw_drop_zone()

    def _draw_drop_zone(self) -> None:
        c = self.drop_canvas
        w = max(c.winfo_width(), 100)
        h = max(c.winfo_height(), 36)
        c.delete("all")
        fill = COLORS["primary_badge_bg"] if self._drop_hover else COLORS["surface_low"]
        outline = COLORS["primary"] if self._drop_hover else COLORS["border"]
        c.create_rectangle(1, 1, w - 2, h - 2, fill=fill, outline=outline, dash=(5, 3), width=1)
        c.create_text(
            w // 2,
            h // 2,
            text="📤 拖拽 .docx 文件或文件夹到此处（或点击选择）",
            fill=COLORS["primary_hover"] if self._drop_hover else COLORS["muted"],
            font=("Microsoft YaHei UI", 8),
        )

    def _select_teaching_mode(self, mode: str) -> None:
        self.var_teaching_mode.set(mode)
        self._update_mode_buttons()
        self._on_option_changed()

    def _update_mode_buttons(self) -> None:
        active = self.var_teaching_mode.get()
        for mode_val, btn in self.mode_buttons.items():
            if mode_val == active:
                btn.configure(
                    bg=COLORS["card"],
                    fg=COLORS["primary_hover"],
                    font=("Microsoft YaHei UI", 9, "bold"),
                )
            else:
                btn.configure(
                    bg=COLORS["surface_container"],
                    fg=COLORS["muted"],
                    font=("Microsoft YaHei UI", 9, "normal"),
                )
        label = TEACHING_MODE_LABELS.get(active, active)
        self.var_status.set(f"就绪 · 已启用原生拖拽支持 · 当前模式：{label}")

    def _update_doc_summary(self) -> None:
        self.var_doc_summary.set(f"共 {len(self.files)} 个文档 · 已导出 {len(self.exported_files)} 个")

    def _bind_shortcuts(self) -> None:
        self.root.bind("<Control-f>", lambda _e: (self.toggle_search_bar(force_open=True), "break")[1])
        self.root.bind("<Control-F>", lambda _e: (self.toggle_search_bar(force_open=True), "break")[1])
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_close(self) -> None:
        self._save_settings()
        self.root.destroy()

    def _settings_payload(self) -> Dict[str, Any]:
        return {
            "comment_prefix": self.var_comment_prefix.get(),
            "output_ext": self.var_output_ext.get(),
            "output_dir": self.var_output_dir.get(),
            "teaching_mode": self.var_teaching_mode.get(),
            "include_h1": self.var_include_h1.get(),
            "include_cn": self.var_include_cn.get(),
            "include_num": self.var_include_num.get(),
            "include_paren": self.var_include_paren.get(),
            "only_1x1": self.var_only_1x1.get(),
            "clean_nbsp": self.var_clean_nbsp.get(),
            "norm_quotes": self.var_norm_quotes.get(),
            "recursive": self.var_recursive.get(),
            "skip_empty": self.var_skip_empty.get(),
            "strip_prompts": self.var_strip_prompts.get(),
            "include_header": self.var_include_header.get(),
        }

    def _load_settings(self) -> None:
        if not self._settings_path or not os.path.isfile(self._settings_path):
            return
        try:
            with open(self._settings_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                return
            str_vars = {
                "comment_prefix": self.var_comment_prefix,
                "output_ext": self.var_output_ext,
                "output_dir": self.var_output_dir,
                "teaching_mode": self.var_teaching_mode,
            }
            bool_vars = {
                "include_h1": self.var_include_h1,
                "include_cn": self.var_include_cn,
                "include_num": self.var_include_num,
                "include_paren": self.var_include_paren,
                "only_1x1": self.var_only_1x1,
                "clean_nbsp": self.var_clean_nbsp,
                "norm_quotes": self.var_norm_quotes,
                "recursive": self.var_recursive,
                "skip_empty": self.var_skip_empty,
                "strip_prompts": self.var_strip_prompts,
                "include_header": self.var_include_header,
            }
            for key, var in str_vars.items():
                if isinstance(data.get(key), str):
                    var.set(data[key])
            for key, var in bool_vars.items():
                if isinstance(data.get(key), bool):
                    var.set(data[key])
        except Exception:
            pass

    def _save_settings(self) -> None:
        if not self._settings_path:
            return
        try:
            parent = os.path.dirname(os.path.abspath(self._settings_path))
            os.makedirs(parent, exist_ok=True)
            with open(self._settings_path, "w", encoding="utf-8") as f:
                json.dump(self._settings_payload(), f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _build_options(self) -> ExtractOptions:
        return ExtractOptions(
            comment_prefix=self.var_comment_prefix.get(),
            include_h1_banner=self.var_include_h1.get(),
            include_chinese_heading=self.var_include_cn.get(),
            include_number_prefix=self.var_include_num.get(),
            include_paren_number=self.var_include_paren.get(),
            only_1x1_table=self.var_only_1x1.get(),
            clean_nbsp=self.var_clean_nbsp.get(),
            normalize_quotes=self.var_norm_quotes.get(),
            output_ext=self.var_output_ext.get(),
            teaching_mode=self.var_teaching_mode.get(),
            skip_empty_sections=self.var_skip_empty.get(),
            strip_prompts=self.var_strip_prompts.get(),
            include_header=self.var_include_header.get(),
        )

    def _auto_load_cwd(self) -> None:
        cwd_files = scan_docx_files(os.getcwd(), recursive=False)
        if cwd_files:
            self._append_files(cwd_files)
            first_iid = self.tree.get_children()[0]
            self.tree.selection_set(first_iid)
            self.tree.focus(first_iid)

    def _norm_key(self, path: str) -> str:
        return os.path.normcase(os.path.abspath(path))

    def _append_files(self, paths: List[str]) -> int:
        added = 0
        for p in paths:
            norm = os.path.abspath(p)
            key = self._norm_key(norm)
            if key not in self._file_keys:
                self._file_keys[key] = norm
                self.files.append(norm)
                self.tree.insert("", tk.END, iid=norm, values=(os.path.basename(norm), "待提取", "-"))
                added += 1
        self._update_doc_summary()
        return added

    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="选择 Word 文档",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        if not paths:
            return
        added = self._append_files(list(paths))
        self.var_status.set(f"已添加 {added} 个文档，当前队列共 {len(self.files)} 个")
        if self.files and not self.current_file:
            first = self.files[0]
            self.tree.selection_set(first)
            self._preview_file(first)

    def scan_folder(self) -> None:
        folder = filedialog.askdirectory(title="选择包含 Word 文档的文件夹")
        if not folder:
            return
        found = scan_docx_files(folder, recursive=self.var_recursive.get())
        if not found:
            messagebox.showinfo("未找到文档", f"在所选目录中未找到 .docx 文件：\n{folder}")
            return
        added = self._append_files(found)
        self.var_status.set(f"扫描完成：新增 {added} 个文档（共 {len(self.files)} 个）")

    def _on_files_dropped(self, paths: List[str]) -> None:
        """处理从 Windows 资源管理器拖拽进窗口的文件或文件夹。"""
        collected: List[str] = []
        for raw_path in paths:
            if os.path.isdir(raw_path):
                collected.extend(scan_docx_files(raw_path, recursive=self.var_recursive.get()))
            elif (
                os.path.isfile(raw_path)
                and raw_path.lower().endswith(".docx")
                and not os.path.basename(raw_path).startswith("~$")
            ):
                collected.append(raw_path)

        if not collected:
            self.var_status.set("拖入的内容中未发现有效的 .docx 文档")
            return

        prev_len = len(self.files)
        added = self._append_files(collected)
        if added > 0:
            target = self.files[prev_len]
        else:
            target = self._file_keys.get(self._norm_key(collected[0]), os.path.abspath(collected[0]))

        if self.tree.exists(target):
            already_selected = self.tree.selection() == (target,)
            self.tree.focus(target)
            self.tree.see(target)
            if already_selected:
                self._preview_file(target)
            else:
                # selection_set 会触发 <<TreeviewSelect>>，避免重复解析两次
                self.tree.selection_set(target)
        else:
            self._preview_file(target)
        self.var_status.set(f"拖拽导入完成：新增 {added} 个文档（当前共 {len(self.files)} 个）")

    def remove_selected(self) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        for iid in sel:
            self.tree.delete(iid)
            if iid in self.files:
                self.files.remove(iid)
            self._file_keys.pop(self._norm_key(iid), None)
            self.results.pop(iid, None)
            self.exported_files.discard(iid)
            if self.current_file == iid:
                self.current_file = None
                self._set_preview_text("-- 已移除当前文档。\n")
                self._reset_metrics()
        self._update_doc_summary()

    def clear_files(self) -> None:
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        self.files.clear()
        self._file_keys.clear()
        self.results.clear()
        self.exported_files.clear()
        self.current_file = None
        self._set_preview_text("-- 队列已清空。\n")
        self._reset_metrics()
        self._update_doc_summary()
        self.var_status.set("队列已清空")

    def choose_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="选择脚本输出目录（留空则输出到原文档同目录）")
        if folder:
            self.var_output_dir.set(folder)
            self._save_settings()

    def open_output_dir(self) -> None:
        target = self.var_output_dir.get().strip()
        if not target:
            target = os.path.dirname(self.current_file) if self.current_file else os.getcwd()
        if os.path.isdir(target):
            if sys.platform == "win32":
                os.startfile(target)  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", target])
        else:
            messagebox.showwarning("目录不存在", f"目录不存在：{target}")

    def _on_select_file(self, _event: object) -> None:
        sel = self.tree.selection()
        if sel:
            self._preview_file(sel[0])

    def _on_option_changed(self) -> None:
        self._save_settings()
        if self.current_file:
            self._preview_file(self.current_file)

    def refresh_current_preview(self) -> None:
        if self.current_file:
            self._preview_file(self.current_file, bypass_cache=True)

    def _reset_metrics(self) -> None:
        self.metric_labels["banners"].configure(text="大标题 0")
        self.metric_labels["headings"].configure(text="章节 0")
        self.metric_labels["blocks"].configure(text="代码块 0")
        self.metric_labels["lines"].configure(text="共 0 行")
        self.metric_labels["ms"].configure(text="0 ms")

    def _make_cache_key(self, path: str, opts: ExtractOptions) -> Tuple[Any, ...]:
        try:
            mtime_ns = os.stat(path).st_mtime_ns
        except OSError:
            mtime_ns = 0
        opts_items = tuple(sorted(asdict(opts).items()))
        return (self._norm_key(path), mtime_ns, opts_items)

    def _preview_file(self, path: str, *, bypass_cache: bool = False) -> None:
        if self._busy:
            return
        self.current_file = path
        self._preview_seq += 1
        seq = self._preview_seq
        opts = self._build_options()
        cache_key = self._make_cache_key(path, opts)

        if not bypass_cache and cache_key in self._preview_cache:
            self._apply_preview_result(path, self._preview_cache[cache_key], seq)
            return

        self.var_status.set(f"正在解析: {os.path.basename(path)} ...")

        def worker() -> None:
            res = extract_scripts_from_docx(path, opts)
            self.root.after(0, lambda: self._on_worker_done(path, res, seq, cache_key))

        threading.Thread(target=worker, daemon=True).start()

    def _on_worker_done(
        self, path: str, res: ExtractResult, seq: int, cache_key: Tuple[Any, ...]
    ) -> None:
        if res.ok:
            self._preview_cache[cache_key] = res
        self._apply_preview_result(path, res, seq)

    def _apply_preview_result(
        self, path: str, res: ExtractResult, seq: Optional[int] = None
    ) -> None:
        if seq is not None and (seq != self._preview_seq or path != self.current_file):
            return
        self.results[path] = res
        if not res.ok:
            if self.tree.exists(path):
                self.tree.item(path, values=(os.path.basename(path), "失败", "-"), tags=("failed",))
            self._set_preview_text(f"-- 解析失败: {res.error}\n")
            self._reset_metrics()
            self.var_status.set(f"解析失败: {res.error}")
            return

        if self.tree.exists(path):
            status_txt = "已导出" if path in self.exported_files else "已预览"
            tags = ("exported",) if path in self.exported_files else ()
            self.tree.item(path, values=(os.path.basename(path), status_txt, f"{res.stats.total_lines} 行"), tags=tags)

        self._set_preview_text(res.content or "-- 未在文档中提取到符合规则的标题或命令。\n")
        s = res.stats
        self.metric_labels["banners"].configure(text=f"大标题 {s.banner_count}")
        self.metric_labels["headings"].configure(text=f"章节 {s.heading_count}")
        self.metric_labels["blocks"].configure(text=f"代码块 {s.code_block_count}")
        self.metric_labels["lines"].configure(text=f"共 {s.total_lines} 行")
        self.metric_labels["ms"].configure(text=f"{s.elapsed_ms:.0f} ms")
        mode_label = TEACHING_MODE_LABELS.get(self.var_teaching_mode.get(), "完整版")
        self.var_status.set(f"预览完成: {os.path.basename(path)} · 模式：{mode_label}")

    def _set_preview_text(self, text: str) -> None:
        lines = text.splitlines() or [""]
        gutter_text = "\n".join(str(i) for i in range(1, len(lines) + 1))

        self.txt_gutter.configure(state=tk.NORMAL)
        self.txt_gutter.delete("1.0", tk.END)
        self.txt_gutter.insert("1.0", gutter_text, "right")
        self.txt_gutter.configure(state=tk.DISABLED)

        self.txt_preview.configure(state=tk.NORMAL)
        self.txt_preview.delete("1.0", tk.END)
        self.txt_preview.insert("1.0", text)
        self._highlight_preview(text)
        self.txt_preview.configure(state=tk.DISABLED)

    def _highlight_preview(self, text: str) -> None:
        lines = text.splitlines()
        for idx, line in enumerate(lines, 1):
            stripped = line.strip()
            if (
                stripped.startswith("-----")
                or re.match(r"^(?:--|#|//)\s*=+$", stripped)
            ):
                self.txt_preview.tag_add("banner", f"{idx}.0", f"{idx}.end")
            elif re.match(r"^(?:--|#|//)\s*\[.+\]$", stripped):
                self.txt_preview.tag_add("section", f"{idx}.0", f"{idx}.end")
            elif stripped.startswith(("--", "#", "//")):
                self.txt_preview.tag_add("comment", f"{idx}.0", f"{idx}.end")
            else:
                for m in SQL_KEYWORDS_RE.finditer(line):
                    self.txt_preview.tag_add("keyword", f"{idx}.{m.start()}", f"{idx}.{m.end()}")
                for m in STRING_RE.finditer(line):
                    self.txt_preview.tag_add("string", f"{idx}.{m.start()}", f"{idx}.{m.end()}")
                for m in PLACEHOLDER_RE.finditer(line):
                    self.txt_preview.tag_add("placeholder", f"{idx}.{m.start()}", f"{idx}.{m.end()}")
        if self.search_bar.winfo_ismapped() and self.var_search.get().strip():
            self._run_search()

    def toggle_search_bar(self, force_open: bool = False) -> None:
        if self.search_bar.winfo_ismapped() and not force_open:
            self.hide_search_bar()
            return
        if not self.search_bar.winfo_ismapped():
            self.search_bar.pack(fill=tk.X, padx=12, pady=(0, 6), before=self.code_wrap)
        self.ent_search.focus_set()
        self.ent_search.selection_range(0, tk.END)
        self._run_search()

    def hide_search_bar(self) -> None:
        if self.search_bar.winfo_ismapped():
            self.search_bar.pack_forget()
        self.txt_preview.tag_remove("search_match", "1.0", tk.END)
        self.txt_preview.tag_remove("search_current", "1.0", tk.END)
        self._search_matches.clear()
        self._search_index = -1
        self.var_search_count.set("0/0")

    def _run_search(self) -> None:
        self.txt_preview.tag_remove("search_match", "1.0", tk.END)
        self.txt_preview.tag_remove("search_current", "1.0", tk.END)
        self._search_matches.clear()
        self._search_index = -1

        query = self.var_search.get()
        if not query:
            self.var_search_count.set("0/0")
            return

        start = "1.0"
        count_var = tk.IntVar()
        while True:
            pos = self.txt_preview.search(query, start, stopindex=tk.END, nocase=True, count=count_var)
            if not pos or count_var.get() == 0:
                break
            end = f"{pos}+{count_var.get()}c"
            self.txt_preview.tag_add("search_match", pos, end)
            self._search_matches.append((pos, end))
            start = end

        if self._search_matches:
            self._search_index = 0
            self._focus_search_match()
        else:
            self.var_search_count.set("0/0")

    def _focus_search_match(self) -> None:
        self.txt_preview.tag_remove("search_current", "1.0", tk.END)
        if not self._search_matches or self._search_index < 0:
            self.var_search_count.set("0/0")
            return
        pos, end = self._search_matches[self._search_index]
        self.txt_preview.tag_add("search_current", pos, end)
        self.txt_preview.see(pos)
        first, _ = self.txt_preview.yview()
        self.txt_gutter.yview_moveto(first)
        self.var_search_count.set(f"{self._search_index + 1}/{len(self._search_matches)}")

    def find_next(self) -> None:
        if not self._search_matches:
            return
        self._search_index = (self._search_index + 1) % len(self._search_matches)
        self._focus_search_match()

    def find_prev(self) -> None:
        if not self._search_matches:
            return
        self._search_index = (self._search_index - 1) % len(self._search_matches)
        self._focus_search_match()

    def copy_preview(self) -> None:
        if not self.current_file or self.current_file not in self.results:
            messagebox.showinfo("提示", "请先选择一个已预览的文档。")
            return
        content = self.results[self.current_file].content
        self.root.clipboard_clear()
        self.root.clipboard_append(content)
        self.var_status.set("已复制全部脚本到剪贴板")
        self.btn_copy.configure(text="✓ 已复制")
        if self._copy_reset_after_id:
            self.root.after_cancel(self._copy_reset_after_id)
        self._copy_reset_after_id = self.root.after(
            1500, lambda: self.btn_copy.configure(text="📋 复制全部")
        )

    def save_current_as(self) -> None:
        if not self.current_file or self.current_file not in self.results:
            messagebox.showinfo("提示", "请先选择一个已预览的文档。")
            return
        res = self.results[self.current_file]
        if not res.ok:
            messagebox.showerror("无法保存", f"当前文档解析失败：{res.error}")
            return

        ext = self.var_output_ext.get()
        mode_suffix = TEACHING_MODE_FILE_SUFFIX.get(self.var_teaching_mode.get(), "")
        default_name = os.path.splitext(os.path.basename(self.current_file))[0] + mode_suffix + ext
        save_path = filedialog.asksaveasfilename(
            title="另存为脚本文件",
            initialfile=default_name,
            defaultextension=ext,
            filetypes=[("SQL 脚本", "*.sql"), ("Shell 脚本", "*.sh"), ("文本文件", "*.txt"), ("所有文件", "*.*")],
        )
        if not save_path:
            return
        opts = self._build_options()
        with open(save_path, "w", encoding="utf-8", newline=opts.line_ending) as f:
            f.writelines(res.lines)
        self.exported_files.add(self.current_file)
        self._update_doc_summary()
        self.var_status.set(f"已保存: {save_path}")

    def export_all(self) -> None:
        if not self.files:
            messagebox.showinfo("提示", "文档队列为空，请先添加 Word 文档。")
            return
        if self._busy:
            return

        self._busy = True
        self.btn_export_all.configure(state=tk.DISABLED)
        self.progress.configure(maximum=len(self.files), value=0)
        opts = self._build_options()
        out_dir = self.var_output_dir.get().strip() or None
        targets = list(self.files)

        def on_progress(idx: int, total: int, path: str, res: ExtractResult, _out_path: Optional[str]) -> None:
            def ui_update() -> None:
                self.results[path] = res
                self.progress.configure(value=idx)
                if res.ok:
                    self.exported_files.add(path)
                status = "已导出" if res.ok else "失败"
                lines = f"{res.stats.total_lines} 行" if res.ok else "-"
                tags = ("exported",) if res.ok else ("failed",)
                if self.tree.exists(path):
                    self.tree.item(path, values=(os.path.basename(path), status, lines), tags=tags)
                self._update_doc_summary()
                self.var_status.set(f"正在导出 ({idx}/{total}): {os.path.basename(path)}")

            self.root.after(0, ui_update)

        def worker() -> None:
            results = batch_extract(targets, output_dir=out_dir, options=opts, on_progress=on_progress)
            ok_cnt = sum(1 for r, _ in results if r.ok)
            fail_cnt = len(results) - ok_cnt

            def done() -> None:
                self._busy = False
                self.btn_export_all.configure(state=tk.NORMAL)
                self.var_status.set(f"批量导出完成：成功 {ok_cnt} 个，失败 {fail_cnt} 个")
                messagebox.showinfo(
                    "批量导出完成",
                    f"共处理 {len(results)} 个文档\n成功: {ok_cnt} 个\n失败: {fail_cnt} 个",
                )

            self.root.after(0, done)

        threading.Thread(target=worker, daemon=True).start()


def launch_gui() -> None:
    """启动原生 Windows GUI。"""
    _enable_windows_dpi_awareness()
    root = tk.Tk()
    WordToSqlApp(root)
    root.mainloop()


if __name__ == "__main__":
    launch_gui()
