# -*- coding: utf-8 -*-
"""DropPrint 拖放打印 —— 主程序。"""
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pdftools
import printer as pr
import store
from ui_common import (
    ACCENT, BG, BORDER, CARD, CARD2, ERR, MUTED, OK, TEXT, WARN,
    HoverButton, apply_theme, font, toast, center_on, inherit_topmost,
)
from ui_tiles import TileWall

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    HAS_DND = True
except Exception:  # noqa: BLE001
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False


def enable_dpi_awareness():
    if os.name != "nt":
        return
    try:
        import ctypes

        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:  # noqa: BLE001
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:  # noqa: BLE001
        pass


APP_NAME = "DropPrint 拖放打印"
APP_VER = "1.1"


# ================================================================== 主窗口
class App:
    def __init__(self, root):
        self.root = root
        self.cfg = store.Config()
        self.queue = pr.PrintQueue()
        self.sumatra = pr.find_sumatra(self.cfg)
        self.default_printer = ""
        self.last_files = []
        self.direct_var = tk.BooleanVar(value=self.cfg.data.get("direct_print", True))
        self._drag_highlight = False

        root.title(f"{APP_NAME}  v{APP_VER}")
        root.geometry("1000x620")
        root.minsize(820, 500)
        root.configure(bg=BG)
        apply_theme(root)
        self._set_icon()

        self._build()
        self._refresh_preset_bar()

        root.after(120, self._probe_env)
        root.bind("<Control-o>", lambda _e: self.choose_files())
        root.bind("<Control-O>", lambda _e: self.choose_files())
        root.bind("<F5>", lambda _e: self._refresh_preset_bar())

    # ------------------------------------------------------------ 图标
    def _set_icon(self):
        ico = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "icon.ico")
        try:
            if os.path.isfile(ico):
                self.root.iconbitmap(ico)
        except Exception:  # noqa: BLE001
            pass

    # ------------------------------------------------------------ 环境探测
    def _probe_env(self):
        def work():
            self.sumatra = pr.find_sumatra(self.cfg)
            dp = pr.default_printer()
            def apply():
                self.default_printer = dp
                if not self.sumatra:
                    self._set_status(
                        "⚠ 没有找到打印引擎（SumatraPDF.exe），请到「设置」里指定", WARN
                    )
                else:
                    self._set_status("就绪 · 把文件拖进来就能打印", OK)
                self._refresh_preset_bar()
            try:
                self.root.after(0, apply)
            except Exception:  # noqa: BLE001
                pass

        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------------------ 布局
    def _build(self):
        outer = tk.Frame(self.root, bg=BG)
        outer.pack(fill="both", expand=True, padx=16, pady=(12, 10))

        # ---- 顶栏
        bar = tk.Frame(outer, bg=BG)
        bar.pack(fill="x")

        tk.Label(bar, text="\U0001F4C4", bg=BG, fg=ACCENT,
                 font=(font()[0], 18)).pack(side="left")
        t1 = tk.Frame(bar, bg=BG)
        t1.pack(side="left", padx=(8, 0))
        tk.Label(t1, text="DropPrint 拖放打印", bg=BG, fg=TEXT,
                 font=(font()[0], 14, "bold")).pack(anchor="w")
        tk.Label(t1, text="文件拖到哪一格，就按那一格的方案打印",
                 bg=BG, fg=MUTED, font=(font()[0], 9)).pack(anchor="w")

        right = tk.Frame(bar, bg=BG)
        right.pack(side="right")
        self.topmost_var = tk.BooleanVar(value=self.cfg.data.get("always_on_top", True))
        tk.Checkbutton(
            right, text="总在最前", variable=self.topmost_var, command=self._toggle_topmost,
            bg=BG, fg=MUTED, selectcolor=CARD2, activebackground=BG,
            activeforeground=TEXT, font=(font()[0], 9), bd=0, highlightthickness=0,
            cursor="hand2",
        ).pack(side="left", padx=(0, 10))
        HoverButton(right, "+ 新建方案", self.new_preset, bg=CARD).pack(
            side="left", padx=4
        )
        HoverButton(right, "打印记录", self.open_history, bg=CARD).pack(
            side="left", padx=4
        )
        HoverButton(right, "设置", self.open_settings, bg=CARD,
                    pad=("10", "7")).pack(side="left", padx=4)
        HoverButton(right, "PDF 工具箱", self.open_pdf_tools, bg=CARD).pack(
            side="left", padx=4
        )
        self._toggle_topmost()

        # ---- 方案卡片墙
        self.wall = TileWall(outer, self)
        self.wall.pack(fill="both", expand=True, pady=(14, 0))

        # ---- 底栏
        foot = tk.Frame(outer, bg=BG)
        foot.pack(fill="x", pady=(10, 0))
        tk.Label(foot, text="提示：右键卡片管理按钮   \uFF5C   把文件拖到卡片上直接打印",
                 bg=BG, fg=MUTED, font=(font()[0], 9)).pack(side="left")
        self.status = tk.Label(foot, text="启动中\u2026", bg=BG, fg=MUTED,
                               font=(font()[0], 9), anchor="e")
        self.status.pack(side="right")


    # ------------------------------------------------------------ 方案
    def _refresh_preset_bar(self):
        """刷新卡片墙（老接口名保留）。"""
        try:
            self.wall.refresh()
        except Exception:  # noqa: BLE001
            pass

    def _draw_drop(self):
        """兼容设置窗口的调用：重画卡片墙。"""
        self._refresh_preset_bar()

    def new_preset(self):
        n = len(self.cfg.presets) + 1
        p = store.new_preset(f"新方案 {n}")
        p["tile"] = store.TILE_COLORS[(n - 1) % len(store.TILE_COLORS)][1]
        self.cfg.add_preset(p)
        self.cfg.set_active(p["id"])
        self._refresh_preset_bar()
        self.open_preset_editor(p["id"])

    def _on_direct_toggle(self):
        self.cfg.data["direct_print"] = bool(self.direct_var.get())
        self.cfg.save()

    def open_preset_editor(self, pid=None):
        from ui_preset import PresetEditor

        preset = self.cfg.preset_by_id(pid) if pid else None
        PresetEditor(self, preset or self.cfg.active())

    # ------------------------------------------------------------ 打印
    def choose_files(self, pid=None):
        start = self.cfg.data.get("last_dir") or os.path.expanduser("~")
        files = filedialog.askopenfilenames(
            title="选择要打印的文件",
            initialdir=start,
            filetypes=[
                ("支持的文件", "*.pdf *.doc *.docx *.xls *.xlsx *.ppt *.pptx *.rtf "
                            "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp *.txt"),
                ("PDF", "*.pdf"),
                ("Word", "*.doc *.docx"),
                ("Excel", "*.xls *.xlsx"),
                ("PPT", "*.ppt *.pptx"),
                ("图片", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.webp"),
                ("全部文件", "*.*"),
            ],
        )
        if files:
            self.cfg.data["last_dir"] = os.path.dirname(files[0])
            self.cfg.save()
            self.handle_files(list(files), pid)

    def handle_files(self, files, preset_id=None):
        files = [f for f in files if os.path.isfile(f)]
        if not files:
            return
        ok_files = []
        bad = []
        for f in files:
            ext = os.path.splitext(f)[1].lower()
            if ext in pr.SUMATRA_EXT or ext in pr.OFFICE_EXT:
                ok_files.append(f)
            else:
                bad.append(os.path.basename(f))
        if bad:
            toast(self.root, "这些格式不支持，已跳过：\n" + "、".join(bad[:5]), "warn")
        if not ok_files:
            return
        self.last_files = ok_files

        preset = self.cfg.preset_by_id(preset_id) if preset_id else None
        if preset and self.cfg.data.get("active_preset") != preset.get("id"):
            self.cfg.set_active(preset["id"])
            self._refresh_preset_bar()
        preset = preset or self.cfg.active()

        if self.direct_var.get():
            self._enqueue(ok_files, preset)
        else:
            self._confirm_then_print(ok_files, preset)

    def _confirm_then_print(self, files, preset=None):
        win = tk.Toplevel(self.root)
        win.title("确认打印")
        win.configure(bg=BG)
        win.transient(self.root)
        win.grab_set()
        win.geometry("520x420")
        apply_theme(win)
        inherit_topmost(self.root, win)
        center_on(self.root, win)

        preset = preset or self.cfg.active()
        tk.Label(win, text="确认要打印这些？", bg=BG, fg=TEXT,
                 font=(font()[0], 13, "bold")).pack(anchor="w", padx=18, pady=(16, 2))
        tk.Label(win, text=store.preset_summary(preset, self.default_printer),
                 bg=BG, fg=ACCENT, font=(font()[0], 9), wraplength=470,
                 justify="left").pack(anchor="w", padx=18)

        box = tk.Frame(win, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        box.pack(fill="both", expand=True, padx=18, pady=12)
        lb = tk.Listbox(box, bg=CARD, fg=TEXT, bd=0, highlightthickness=0,
                        font=(font()[0], 9), selectbackground=CARD2)
        lb.pack(fill="both", expand=True, padx=1, pady=1)
        for f in files:
            lb.insert("end", "  " + os.path.basename(f))

        info = tk.Label(win, text="正在统计页数…", bg=BG, fg=MUTED,
                        font=(font()[0], 9))
        info.pack(anchor="w", padx=18)

        def count():
            total = 0
            for f in files:
                n = pr.count_pages(f) if os.path.splitext(f)[1].lower() not in pr.OFFICE_EXT else 0
                total += n
            sheets = pr.paper_sheets(total, preset) if total else 0
            if total:
                txt = f"共 {len(files)} 个文件 · 约 {total} 页 · 约 {sheets} 张纸"
            else:
                txt = f"共 {len(files)} 个文件（Office 文档在打印时才算页数）"
            def apply():
                try:
                    info.configure(text=txt)
                except Exception:  # noqa: BLE001
                    pass
            try:
                self.root.after(0, apply)
            except Exception:  # noqa: BLE001
                pass

        threading.Thread(target=count, daemon=True).start()

        btns = tk.Frame(win, bg=BG)
        btns.pack(fill="x", padx=18, pady=(4, 16))

        def do_print():
            win.destroy()
            self._enqueue(files, preset)

        HoverButton(btns, "开始打印", do_print, bg=ACCENT, fg="#ffffff",
                    hover="#3a6fd8", pad=("22", "9"),
                    f=(font()[0], 10, "bold")).pack(side="right")
        HoverButton(btns, "取消", win.destroy, bg=CARD2).pack(side="right", padx=(0, 10))

    def _enqueue(self, files, preset=None):
        preset = preset or self.cfg.active()
        sumatra = self.sumatra or pr.find_sumatra(self.cfg)
        if not sumatra:
            messagebox.showwarning(
                "缺少打印引擎",
                "没有找到 SumatraPDF.exe。\n\n请点右上角「设置」，指定打印引擎的位置。",
                parent=self.root,
            )
            return
        self._set_status(f"正在打印 {len(files)} 个文件…", ACCENT)
        pname = preset.get("name", "方案")
        for f in files:
            self.queue.add(
                f, preset, sumatra,
                lambda _p, _r, _n=pname: self._on_print_done(_p, _r, _n),
            )

    def _on_print_done(self, path, res, preset_name=""):
        def apply():
            name = os.path.basename(path)
            state = "✅ 已发送" if res.ok else "❌ 失败"
            if not res.ok:
                toast(self.root, f"{name}\n{res.msg}", "err", 4200)
            else:
                toast(self.root, f"{name} 已发送到打印机", "ok", 2000)
            self.cfg.add_history({
                "file": name, "preset": preset_name or "-",
                "pages": res.pages, "state": state,
            })
            self._set_status(f"完成：{name}" if res.ok else f"失败：{name} — {res.msg}",
                             OK if res.ok else ERR)

        try:
            self.root.after(0, apply)
        except Exception:  # noqa: BLE001
            pass

    # ------------------------------------------------------------ 记录窗口
    def open_history(self):
        win = tk.Toplevel(self.root)
        win.title("打印记录")
        win.configure(bg=BG)
        win.transient(self.root)
        win.geometry("760x460")
        apply_theme(win)
        inherit_topmost(self.root, win)
        center_on(self.root, win)

        head = tk.Frame(win, bg=BG)
        head.pack(fill="x", padx=14, pady=(12, 6))
        tk.Label(head, text="最近打印记录", bg=BG, fg=TEXT,
                 font=(font()[0], 12, "bold")).pack(side="left")

        wrap = tk.Frame(win, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        wrap.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        tree = ttk.Treeview(
            wrap, columns=("time", "file", "preset", "pages", "state"),
            show="headings", height=14,
        )
        for c, t, w, a in (
            ("time", "时间", 108, "w"),
            ("file", "文件", 280, "w"),
            ("preset", "方案", 200, "w"),
            ("pages", "页/张", 80, "center"),
            ("state", "状态", 100, "w"),
        ):
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.tag_configure("err", foreground=ERR)
        tree.pack(fill="both", expand=True, padx=1, pady=1)

        def clear():
            self.cfg.clear_history()
            self._fill_history(tree)
            self._set_status("记录已清空", MUTED)

        foot = tk.Frame(win, bg=BG)
        foot.pack(fill="x", padx=14, pady=(0, 12))
        HoverButton(foot, "清空记录", clear, bg=CARD2, f=font(9)).pack(side="left")
        HoverButton(foot, "关闭", win.destroy, bg=CARD2, f=font(9)).pack(side="right")

        self._fill_history(tree)

    def _fill_history(self, tree):
        for i in tree.get_children():
            tree.delete(i)
        for h in self.cfg.data.get("history", [])[:60]:
            pages = h.get("pages") or 0
            state = h.get("state", "")
            item = tree.insert(
                "", "end",
                values=(h.get("ts", ""), h.get("file", ""), h.get("preset", ""),
                        f"{pages}页" if pages else "-", state),
            )
            if "失败" in state:
                tree.item(item, tags=("err",))

    # ------------------------------------------------------------ 其他窗口
    def open_settings(self):
        from ui_settings import SettingsWindow

        SettingsWindow(self)

    def open_pdf_tools(self):
        from ui_pdftools import PdfToolsWindow

        PdfToolsWindow(self)

    def _toggle_topmost(self):
        v = bool(self.topmost_var.get())
        self.cfg.data["always_on_top"] = v
        try:
            self.root.attributes("-topmost", v)
        except tk.TclError:
            pass
        self.cfg.save()

    def _set_status(self, text, color=MUTED):
        try:
            self.status.configure(text=text, fg=color)
        except Exception:  # noqa: BLE001
            pass


# ================================================================== 入口
def main():
    enable_dpi_awareness()
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    app = App(root)

    def on_close():
        try:
            app.cfg.save()
        except Exception:  # noqa: BLE001
            pass
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)
    root.mainloop()


if __name__ == "__main__":
    main()
