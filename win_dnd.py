"""基于纯标准库 ctypes 的原生 Windows 文件拖拽支持（零第三方依赖）。"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import queue
import sys
import tkinter as tk
from typing import Any, Callable, Dict, List

WM_DROPFILES = 0x0233
WM_COPYGLOBALDATA = 0x0049
WM_COPYDATA = 0x004A
MSGFLT_ALLOW = 1
GWLP_WNDPROC = -4


def enable_file_drop(root: tk.Tk, callback: Callable[[List[str]], None]) -> bool:
    """为 Tkinter 顶层窗口启用 Windows 资源管理器文件拖拽接收。

    成功返回 True；非 Windows 平台或挂载失败返回 False。
    """
    if sys.platform != "win32":
        return False

    try:
        root.update_idletasks()
        child_hwnd = int(root.winfo_id())
        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32

        is_64bit = ctypes.sizeof(ctypes.c_void_p) == 8
        LONG_PTR = ctypes.c_longlong if is_64bit else ctypes.c_long
        WNDPROC = ctypes.WINFUNCTYPE(
            LONG_PTR, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM
        )

        user32.GetParent.argtypes = [wintypes.HWND]
        user32.GetParent.restype = wintypes.HWND

        hwnd = user32.GetParent(child_hwnd) or child_hwnd

        if is_64bit:
            get_wnd_long = user32.GetWindowLongPtrW
            set_wnd_long = user32.SetWindowLongPtrW
        else:
            get_wnd_long = user32.GetWindowLongW
            set_wnd_long = user32.SetWindowLongW

        get_wnd_long.argtypes = [wintypes.HWND, ctypes.c_int]
        get_wnd_long.restype = LONG_PTR
        set_wnd_long.argtypes = [wintypes.HWND, ctypes.c_int, LONG_PTR]
        set_wnd_long.restype = LONG_PTR

        user32.CallWindowProcW.argtypes = [
            LONG_PTR,
            wintypes.HWND,
            wintypes.UINT,
            wintypes.WPARAM,
            wintypes.LPARAM,
        ]
        user32.CallWindowProcW.restype = LONG_PTR

        shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        shell32.DragAcceptFiles.restype = None

        shell32.DragQueryFileW.argtypes = [
            wintypes.HANDLE,
            wintypes.UINT,
            wintypes.LPWSTR,
            wintypes.UINT,
        ]
        shell32.DragQueryFileW.restype = wintypes.UINT

        shell32.DragFinish.argtypes = [wintypes.HANDLE]
        shell32.DragFinish.restype = None

        # 允许从低权限进程拖入（如普通权限资源管理器拖入管理员进程时）
        try:
            user32.ChangeWindowMessageFilterEx.argtypes = [
                wintypes.HWND,
                wintypes.UINT,
                wintypes.DWORD,
                ctypes.c_void_p,
            ]
            user32.ChangeWindowMessageFilterEx.restype = wintypes.BOOL
            user32.ChangeWindowMessageFilterEx(hwnd, WM_DROPFILES, MSGFLT_ALLOW, None)
            user32.ChangeWindowMessageFilterEx(hwnd, WM_COPYGLOBALDATA, MSGFLT_ALLOW, None)
            user32.ChangeWindowMessageFilterEx(hwnd, WM_COPYDATA, MSGFLT_ALLOW, None)
        except Exception:
            pass

        shell32.DragAcceptFiles(hwnd, True)
        orig_wndproc = get_wnd_long(hwnd, GWLP_WNDPROC)
        drop_queue: queue.Queue[List[str]] = queue.Queue()
        state: Dict[str, Any] = {"after_id": None, "stopped": False}

        def _wndproc(h: int, msg: int, wparam: int, lparam: int) -> int:
            if msg == WM_DROPFILES:
                if not wparam:
                    return 0
                hdrop = wintypes.HANDLE(wparam)
                try:
                    count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                    dropped: List[str] = []
                    for idx in range(count):
                        length = shell32.DragQueryFileW(hdrop, idx, None, 0)
                        if length > 0:
                            buf = ctypes.create_unicode_buffer(length + 1)
                            shell32.DragQueryFileW(hdrop, idx, buf, length + 1)
                            dropped.append(buf.value)
                    if dropped:
                        # 绝不在 WndProc 回调中直接调用 root.after / Tkinter API（此时主循环未持有 GIL）
                        drop_queue.put(dropped)
                except Exception:
                    pass
                finally:
                    shell32.DragFinish(hdrop)
                return 0
            return user32.CallWindowProcW(orig_wndproc, h, msg, wparam, lparam)

        def _poll_drops() -> None:
            if state["stopped"]:
                return
            try:
                while True:
                    paths = drop_queue.get_nowait()
                    callback(paths)
            except queue.Empty:
                pass
            finally:
                if not state["stopped"]:
                    try:
                        state["after_id"] = root.after(50, _poll_drops)
                    except tk.TclError:
                        state["stopped"] = True

        proc_ref = WNDPROC(_wndproc)
        new_ptr = ctypes.cast(proc_ref, ctypes.c_void_p).value
        if not new_ptr:
            return False

        set_wnd_long(hwnd, GWLP_WNDPROC, LONG_PTR(new_ptr))
        state["after_id"] = root.after(50, _poll_drops)

        # 保持引用防止被 GC 回收，并在销毁时恢复原窗口过程
        root._win_dnd_ref = (proc_ref, orig_wndproc, hwnd, drop_queue, state)  # type: ignore[attr-defined]

        def _cleanup(event: tk.Event) -> None:
            if event.widget is root and hasattr(root, "_win_dnd_ref"):
                state["stopped"] = True
                if state["after_id"] is not None:
                    try:
                        root.after_cancel(state["after_id"])
                    except Exception:
                        pass
                try:
                    _, orig, target_hwnd, _, _ = root._win_dnd_ref  # type: ignore[attr-defined]
                    set_wnd_long(target_hwnd, GWLP_WNDPROC, orig)
                except Exception:
                    pass
                finally:
                    delattr(root, "_win_dnd_ref")

        root.bind("<Destroy>", _cleanup, add="+")
        return True
    except Exception:
        return False
