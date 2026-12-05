# -*- coding: utf-8 -*-
"""设置窗口：打印引擎、外部 PDF 工具、行为开关。"""
import os
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk

import printer as pr
import winutil
from ui_common import (
    ACCENT, BG, BORDER, CARD, CARD2, MUTED, OK, TEXT, WARN, HoverButton,
    apply_theme, font, toast, center_on, inherit_topmost,
)


class SettingsWindow:
    def __init__(self, app):
        self.app = app
        self.cfg = app.cfg
        self.win = tk.Toplevel(app.root)
        self.win.title("设置")
        self.win.configure(bg=BG)
        self.win.geometry("640x560")
        self.win.transient(app.root)
        inherit_topmost(app.root, self.win)
        center_on(app.root, self.win)
        self.win.grab_set()
        apply_theme(self.win)
        self._build()

    def _section(self, parent, title, desc=""):
        card = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", pady=(0, 12))
        tk.Label(card, text=title, bg=CARD, fg=TEXT,
                 font=(font()[0], 10, "bold")).pack(anchor="w", padx=14, pady=(12, 0))
        if desc:
            tk.Label(card, text=desc, bg=CARD, fg=MUTED, font=(font()[0], 8),
                     justify="left", wraplength=560).pack(anchor="w", padx=14, pady=(2, 0))
        body = tk.Frame(card, bg=CARD)
        body.pack(fill="x", padx=14, pady=(8, 14))
        return body

    def _build(self):
        head = tk.Frame(self.win, bg=BG)
        head.pack(fill="x", padx=18, pady=(16, 12))
        tk.Label(head, text="设置", bg=BG, fg=TEXT,
                 font=(font()[0], 14, "bold")).pack(anchor="w")

        # ---- 打印引擎
        b1 = self._section(
            self.win, "打印引擎 (SumatraPDF)",
            "负责静默打印，支持指定纸张 / 彩色 / 双面 / 份数 / 纸盒。\n"
            "程序会在自身目录下找 engine\\SumatraPDF.exe，找不到就手动指定。",
        )
        row = tk.Frame(b1, bg=CARD)
        row.pack(fill="x")
        self.sumatra_var = tk.StringVar(
            value=self.cfg.data.get("sumatra_path") or pr.find_sumatra(self.cfg)
        )
        ttk.Entry(row, textvariable=self.sumatra_var, font=font(9)).pack(
            side="left", fill="x", expand=True)
        HoverButton(row, "浏览", self._pick_sumatra, bg=CARD2,
                    pad=("12", "6"), f=font(9)).pack(side="left", padx=6)
        HoverButton(row, "检测", self._detect_sumatra, bg=CARD2,
                    pad=("12", "6"), f=font(9)).pack(side="left")

        self.engine_state = tk.Label(
            b1, text="", bg=CARD, fg=MUTED, font=(font()[0], 8), justify="left"
        )
        self.engine_state.pack(anchor="w", pady=(8, 0))
        self._check_engine()

        # ---- 信创 PDF 工具箱
        b2 = self._section(
            self.win, "信创 PDF 工具箱（外部程序）",
            "填上本机那个程序的位置，PDF 工具箱里就能一键用它打开文件。\n"
            "留空的话程序会自动在 Program Files 里找带 PDF 字样的程序。",
        )
        row2 = tk.Frame(b2, bg=CARD)
        row2.pack(fill="x")
        self.xc_var = tk.StringVar(value=self.cfg.data.get("xc_pdf_path") or "")
        ttk.Entry(row2, textvariable=self.xc_var, font=font(9)).pack(
            side="left", fill="x", expand=True)
        HoverButton(row2, "浏览", self._pick_xc, bg=CARD2,
                    pad=("12", "6"), f=font(9)).pack(side="left", padx=6)
        HoverButton(row2, "自动查找", self._auto_xc, bg=CARD2,
                    pad=("12", "6"), f=font(9)).pack(side="left")

        # ---- 行为
        b3 = self._section(self.win, "行为")
        self.direct_var = tk.BooleanVar(value=self.cfg.data.get("direct_print", True))
        tk.Checkbutton(
            b3, text="拖进来直接打印（不弹确认框）", variable=self.direct_var,
            bg=CARD, fg=TEXT, selectcolor=CARD2, activebackground=CARD,
            activeforeground=TEXT, font=(font()[0], 9), bd=0, highlightthickness=0,
            cursor="hand2",
        ).pack(anchor="w")

        self.top_var = tk.BooleanVar(value=self.cfg.data.get("always_on_top", True))
        tk.Checkbutton(
            b3, text="窗口总在最前（店里方便）", variable=self.top_var,
            bg=CARD, fg=TEXT, selectcolor=CARD2, activebackground=CARD,
            activeforeground=TEXT, font=(font()[0], 9), bd=0, highlightthickness=0,
            cursor="hand2",
        ).pack(anchor="w", pady=(6, 0))

        self.hist_var = tk.BooleanVar(value=self.cfg.data.get("keep_history", True))
        tk.Checkbutton(
            b3, text="保留打印记录（只存文件名，不存文件内容）", variable=self.hist_var,
            bg=CARD, fg=TEXT, selectcolor=CARD2, activebackground=CARD,
            activeforeground=TEXT, font=(font()[0], 9), bd=0, highlightthickness=0,
            cursor="hand2",
        ).pack(anchor="w", pady=(6, 0))

        b4 = self._section(self.win, "数据")
        HoverButton(b4, "打开配置与记录文件夹", self._open_cfg_dir, bg=CARD2,
                    pad=("12", "6"), f=font(9)).pack(side="left")
        tk.Label(b4, text=winutil.data_dir(), bg=CARD, fg=MUTED,
                 font=(font()[0], 8)).pack(side="left", padx=10)

        foot = tk.Frame(self.win, bg=BG)
        foot.pack(fill="x", padx=18, pady=(4, 16))
        HoverButton(foot, "保存", self._save, bg=ACCENT, fg="#ffffff",
                    hover="#3a6fd8", pad=("22", "9"),
                    f=(font()[0], 10, "bold")).pack(side="right")
        HoverButton(foot, "关闭", self.win.destroy, bg=CARD2).pack(
            side="right", padx=(0, 10))

    # ---------------------------------------------------------
    def _check_engine(self):
        p = self.sumatra_var.get()
        if p and os.path.isfile(p):
            self.engine_state.configure(
                text=f"✅ 已找到：{p}", fg=OK)
        else:
            self.engine_state.configure(
                text="⚠ 还没找到打印引擎，拖放打印会失败", fg=WARN)

    def _pick_sumatra(self):
        p = filedialog.askopenfilename(
            title="选择 SumatraPDF.exe",
            filetypes=[("可执行文件", "*.exe"), ("全部", "*.*")],
        )
        if p:
            self.sumatra_var.set(p)
            self._check_engine()

    def _detect_sumatra(self):
        old = self.cfg.data.get("sumatra_path", "")
        self.cfg.data["sumatra_path"] = ""
        found = pr.find_sumatra(self.cfg)
        self.cfg.data["sumatra_path"] = old
        if found:
            self.sumatra_var.set(found)
            toast(self.app.root, "找到打印引擎了", "ok")
        else:
            toast(self.app.root, "没找到，请手动指定 SumatraPDF.exe", "warn")
        self._check_engine()

    def _pick_xc(self):
        p = filedialog.askopenfilename(
            title="选择 PDF 工具箱程序",
            filetypes=[("可执行文件", "*.exe"), ("全部", "*.*")],
        )
        if p:
            self.xc_var.set(p)

    def _auto_xc(self):
        found = winutil.find_xc_pdfbox()
        if found:
            self.xc_var.set(found)
            toast(self.app.root, "找到 PDF 工具箱程序了", "ok")
        else:
            toast(self.app.root, "没自动找到，请手动指定", "warn")

    def _open_cfg_dir(self):
        winutil.open_with_default(winutil.data_dir())

    def _save(self):
        self.cfg.data["sumatra_path"] = self.sumatra_var.get().strip()
        self.cfg.data["xc_pdf_path"] = self.xc_var.get().strip()
        self.cfg.data["direct_print"] = bool(self.direct_var.get())
        self.cfg.data["always_on_top"] = bool(self.top_var.get())
        self.cfg.data["keep_history"] = bool(self.hist_var.get())
        self.cfg.save()

        self.app.sumatra = pr.find_sumatra(self.cfg)
        self.app.direct_var.set(self.cfg.data["direct_print"])
        self.app.topmost_var.set(self.cfg.data["always_on_top"])
        self.app._toggle_topmost()
        self.app._draw_drop()
        toast(self.app.root, "设置已保存", "ok")
        self.win.destroy()
