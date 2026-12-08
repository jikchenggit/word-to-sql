"""Word -> SQL 教学脚本提取器综合自动化测试（核心引擎 + GUI + Win32 拖拽回归）。"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import faulthandler
import json
import os
import shutil
import sys
import tempfile
import tkinter as tk
import unittest

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from extractor import (
    ExtractOptions,
    ExtractResult,
    ExtractStats,
    _display_width,
    _format_banner,
    batch_extract,
    extract_scripts_from_docx,
    save_extract_result,
)
from gui import WordToSqlApp
from win_dnd import WM_DROPFILES

faulthandler.enable()

KCP_DOCX = os.path.join(ROOT_DIR, "KCP-07事务日志和归档-V0.88-V9R1.docx")
UNIT07_DOCX = os.path.join(
    ROOT_DIR, "UNIT07-ORA2KES国产替代（命令行）-01oracle40部署同步程序-V0.44.docx"
)


class DROPFILES(ctypes.Structure):
    _fields_ = [
        ("pFiles", wintypes.DWORD),
        ("pt", wintypes.POINT),
        ("fNC", wintypes.BOOL),
        ("fWide", wintypes.BOOL),
    ]


def _make_hdrop(paths: list[str]) -> int:
    joined = "\0".join(paths) + "\0\0"
    data = joined.encode("utf-16-le")
    header_size = ctypes.sizeof(DROPFILES)
    kernel32 = ctypes.windll.kernel32
    kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    hdrop = kernel32.GlobalAlloc(0x0042, header_size + len(data))
    ptr = kernel32.GlobalLock(hdrop)
    df = DROPFILES(pFiles=header_size, fNC=0, fWide=1)
    ctypes.memmove(ptr, ctypes.byref(df), header_size)
    ctypes.memmove(ptr + header_size, data, len(data))
    kernel32.GlobalUnlock(hdrop)
    return hdrop


class TestExtractorBeautification(unittest.TestCase):
    """提取与美化引擎测试。"""

    def test_banner_alignment_and_prefixes(self) -> None:
        for prefix in ("-- ", "--", "# ", "// "):
            lines = _format_banner("LAB01-查看WAL文件总大小", prefix, 74)
            self.assertEqual(len(lines), 3)
            expected_prefix = prefix.rstrip() + " "
            for ln in lines:
                self.assertTrue(ln.startswith(expected_prefix))
            self.assertEqual(_display_width(lines[0]), _display_width(lines[2]))
            self.assertLessEqual(_display_width(lines[1]), _display_width(lines[0]))

    def test_skip_empty_sections_on_real_kcp_docx(self) -> None:
        if not os.path.exists(KCP_DOCX):
            self.skipTest("Sample KCP docx not found")

        res_skip = extract_scripts_from_docx(KCP_DOCX, ExtractOptions(skip_empty_sections=True))
        self.assertTrue(res_skip.ok, res_skip.error)
        self.assertGreater(res_skip.stats.code_block_count, 30)
        # 无命令的空章节不应出现
        self.assertNotIn("本章内容概览", res_skip.content)
        self.assertNotIn("一、WAL概述", res_skip.content)
        # 有效章节和目录应存在
        self.assertIn("来源文档 : KCP-07事务日志和归档-V0.88-V9R1.docx", res_skip.content)
        self.assertIn("章节目录 :", res_skip.content)
        self.assertIn("-- [一、在KES服务器端查看]\n[kingbase@node1 ~]$", res_skip.content)
        # 末尾不能有多余空行
        self.assertTrue(res_skip.content.endswith("\n"))
        self.assertFalse(res_skip.content.endswith("\n\n"))

        res_keep = extract_scripts_from_docx(KCP_DOCX, ExtractOptions(skip_empty_sections=False))
        self.assertTrue(res_keep.ok, res_keep.error)
        self.assertIn("本章内容概览", res_keep.content)
        self.assertIn("一、WAL概述", res_keep.content)

    def test_real_unit07_large_docx_and_prompt_stripping(self) -> None:
        if not os.path.exists(UNIT07_DOCX):
            self.skipTest("Sample UNIT07 docx not found")

        res_norm = extract_scripts_from_docx(UNIT07_DOCX, ExtractOptions(strip_prompts=False))
        self.assertTrue(res_norm.ok, res_norm.error)
        self.assertIn("-- --- 修改成以下内容 ---", res_norm.content)
        self.assertIn("root# vi /etc/hosts", res_norm.content)
        self.assertNotIn("root#  vi /etc/hosts", res_norm.content)

        res_strip = extract_scripts_from_docx(UNIT07_DOCX, ExtractOptions(strip_prompts=True))
        self.assertTrue(res_strip.ok, res_strip.error)
        self.assertIn("\nvi /etc/hosts\n", res_strip.content)
        self.assertNotIn("\nroot# vi /etc/hosts\n", res_strip.content)
        self.assertNotIn("\nflysync> ", res_strip.content)

    def test_teaching_modes_and_exercise_masking(self) -> None:
        if not os.path.exists(UNIT07_DOCX):
            self.skipTest("Sample UNIT07 docx not found")

        res_cmd = extract_scripts_from_docx(
            UNIT07_DOCX, ExtractOptions(teaching_mode="commands_only")
        )
        self.assertTrue(res_cmd.ok)
        self.assertNotIn("来源文档 :", res_cmd.content)
        self.assertNotIn("-- [", res_cmd.content)

        res_ex = extract_scripts_from_docx(
            UNIT07_DOCX, ExtractOptions(teaching_mode="exercise")
        )
        self.assertTrue(res_ex.ok)
        self.assertIn("<IP地址>", res_ex.content)
        self.assertNotIn("192.168.40.40", res_ex.content)

    def test_lf_line_endings_and_batch_collision_protection(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            # 1. 验证 LF vs CRLF 写出
            res = ExtractResult(
                source_path=os.path.join(tmp, "demo.docx"),
                lines=["-- line 1\n", "SELECT 1;\n"],
                stats=ExtractStats(total_lines=2),
            )
            lf_path = save_extract_result(res, output_dir=tmp, output_ext=".sql", line_ending="\n")
            with open(lf_path, "rb") as f:
                raw_lf = f.read()
            self.assertNotIn(b"\r\n", raw_lf)
            self.assertIn(b"\n", raw_lf)

            crlf_path = save_extract_result(
                res, output_dir=tmp, output_ext=".sql", filename_suffix="_crlf", line_ending="\r\n"
            )
            with open(crlf_path, "rb") as f:
                raw_crlf = f.read()
            self.assertIn(b"\r\n", raw_crlf)

            # 2. 验证同批次同名文件防覆盖
            if os.path.exists(KCP_DOCX):
                sub1 = os.path.join(tmp, "a")
                sub2 = os.path.join(tmp, "b")
                out_dir = os.path.join(tmp, "out")
                os.makedirs(sub1)
                os.makedirs(sub2)
                f1 = os.path.join(sub1, "same.docx")
                f2 = os.path.join(sub2, "same.docx")
                shutil.copy2(KCP_DOCX, f1)
                shutil.copy2(KCP_DOCX, f2)
                batch_res = batch_extract([f1, f2], output_dir=out_dir)
                out_paths = [p for r, p in batch_res if r.ok and p]
                self.assertEqual(len(out_paths), 2)
                self.assertNotEqual(
                    os.path.normcase(out_paths[0]), os.path.normcase(out_paths[1])
                )
                self.assertTrue(os.path.exists(out_paths[0]))
                self.assertTrue(os.path.exists(out_paths[1]))


class TestGuiAndDndRegression(unittest.TestCase):
    """GUI 状态、竞态保护、缓存、搜索、配置持久化与 Win32 拖拽回归测试。"""

    def test_gui_wm_dropfiles_no_crash_and_case_dedup(self) -> None:
        if not os.path.exists(KCP_DOCX):
            self.skipTest("Sample KCP docx not found")

        with tempfile.TemporaryDirectory() as tmp:
            settings_file = os.path.join(tmp, "settings.json")
            root = tk.Tk()
            root.withdraw()
            try:
                app = WordToSqlApp(root, settings_path=settings_file, auto_load_cwd=False)
                self.assertTrue(app._dnd_enabled)

                hwnd = root._win_dnd_ref[2]  # type: ignore[attr-defined]
                lower_path = KCP_DOCX[0].lower() + KCP_DOCX[1:]
                upper_path = KCP_DOCX[0].upper() + KCP_DOCX[1:]
                hdrop = _make_hdrop([lower_path, upper_path])

                user32 = ctypes.windll.user32
                user32.PostMessageW.argtypes = [
                    wintypes.HWND,
                    wintypes.UINT,
                    wintypes.WPARAM,
                    wintypes.LPARAM,
                ]
                user32.PostMessageW.restype = wintypes.BOOL
                user32.PostMessageW(hwnd, WM_DROPFILES, hdrop, 0)

                root.after(2500, root.quit)
                root.mainloop()

                # Windows 下大小写不同的同一路径应去重为 1 条
                self.assertEqual(len(app.files), 1)
                self.assertIn(app.files[0], app.results)
                self.assertTrue(app.results[app.files[0]].ok)
            finally:
                root.destroy()

    def test_gui_race_protection_cache_search_and_settings(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            settings_file = os.path.join(tmp, "settings.json")
            root = tk.Tk()
            root.withdraw()
            try:
                app = WordToSqlApp(root, settings_path=settings_file, auto_load_cwd=False)

                # 1. 验证竞态保护：旧序列号结果不能覆盖当前选中的文件
                file_a = os.path.join(tmp, "a.docx")
                file_b = os.path.join(tmp, "b.docx")
                app.current_file = file_b
                app._preview_seq = 5
                stale_res = ExtractResult(
                    source_path=file_a,
                    lines=["-- stale\n"],
                    stats=ExtractStats(total_lines=1),
                )
                app._apply_preview_result(file_a, stale_res, seq=4)
                self.assertNotIn(file_a, app.results)

                fresh_res = ExtractResult(
                    source_path=file_b,
                    lines=["-- fresh\n", "SELECT 'hello_search' FROM dual;\n"],
                    stats=ExtractStats(total_lines=2, code_block_count=1),
                )
                app._apply_preview_result(file_b, fresh_res, seq=5)
                self.assertIn(file_b, app.results)

                # 2. 验证 Ctrl+F 查找高亮
                app.toggle_search_bar(force_open=True)
                app.var_search.set("hello_search")
                app.root.update_idletasks()
                self.assertEqual(len(app._search_matches), 1)
                self.assertEqual(app.var_search_count.get(), "1/1")
                app.hide_search_bar()
                self.assertEqual(app.var_search_count.get(), "0/0")

                # 3. 验证缓存键命中
                if os.path.exists(KCP_DOCX):
                    app._append_files([KCP_DOCX])
                    opts = app._build_options()
                    key = app._make_cache_key(KCP_DOCX, opts)
                    app._preview_cache[key] = fresh_res
                    app._preview_file(KCP_DOCX)
                    self.assertIs(app.results[KCP_DOCX], fresh_res)

                # 4. 验证配置持久化与重新加载
                app.var_strip_prompts.set(True)
                app.var_comment_prefix.set("# ")
                app._save_settings()
                self.assertTrue(os.path.isfile(settings_file))
                with open(settings_file, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                self.assertTrue(saved["strip_prompts"])
                self.assertEqual(saved["comment_prefix"], "# ")
            finally:
                root.destroy()

            # 新实例应自动恢复配置
            root2 = tk.Tk()
            root2.withdraw()
            try:
                app2 = WordToSqlApp(root2, settings_path=settings_file, auto_load_cwd=False)
                self.assertTrue(app2.var_strip_prompts.get())
                self.assertEqual(app2.var_comment_prefix.get(), "# ")
            finally:
                root2.destroy()


if __name__ == "__main__":
    unittest.main()
