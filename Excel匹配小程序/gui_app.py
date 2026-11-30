# -*- coding: utf-8 -*-
"""
Excel 数据匹配 · 图形界面版
--------------------------------
双击运行，选两个 Excel，点一下，出结果。
支持把文件直接拖到对应的卡片上；也支持把文件拖到本程序的图标上（自动带参数打开）。

打包命令（已在项目里执行过）：
    pyinstaller --noconfirm --onefile --windowed --name 合并工具 gui_app.py
"""

import os  #操作系统接口，用来获取文件大小、判断文件、路径处理
import sys  #Python 解释器相关，一般用来获取程序路径、退出程序
import threading #多线程，**防止 Excel 处理时 GUI 卡死**（很关键，耗时操作放子线程跑）
import traceback  #打印详细报错堆栈，出错的时候方便调试看哪里崩了
from collections import deque   #拖拽消息队列：窗口过程只往里塞，主线程再取出来处理

import tkinter as tk  #GUI 主库，做窗口界面
from tkinter import filedialog, messagebox   #弹出选择文件窗口

import merge_excel as mx   #关键：导入自己写的业务脚本 `merge_excel.py`，别名 `mx`，真正做 excel 匹配 / 合并逻辑都在这个文件里

APP_TITLE = "Excel 数据匹配" #窗口标题文字
ACCENT = "#2F6FED"        #主蓝色（按钮正常蓝色）
ACCENT_DARK = "#1F56C6"   #深蓝（按钮按下 / 悬浮深色）
BG = "#F4F6F9"             #窗口整体背景色（浅灰）
CARD_BG = "#FFFFFF"
BORDER = "#E1E6ED"
TEXT = "#1F2733"
MUTED = "#7A8699"
OK_FG = "#1E7A46"      #成功文字绿色
WARN_FG = "#C0392B"    #警告 / 错误红色

FONT = "Microsoft YaHei UI"     #全局字体，微软雅黑 UI
VALID_EXT = (".xlsx", ".xlsm")

# 拖拽用到的 ctypes 回调对象：一旦装进窗口，就必须一直有人引用着。
# 被 Python 回收 = 窗口过程指针变野指针 = 整个程序瞬间崩溃（界面直接消失，且没有报错）。
_DROP_KEEPALIVE = []


# 说明：早期版本这里有个 sniff_kind()，靠读表头关键字猜"这个文件是身高表还是年龄表"。
# 后来删掉了 —— 猜错反而更麻烦，改成由用户自己决定放哪张卡片（拖到哪张就是哪张）。


class Card:
    """一张文件卡片：序号 + 标题 + 选择按钮 + 文件名 + 取值列 + 识别信息"""

    _hint = ""      # 空卡片时的提示文字（__init__ 里会覆盖成真的 hint）

    def __init__(self, parent, index, title, hint, on_pick, on_change=None):
        self.on_pick = on_pick
        self.on_change = on_change   # 换过列之后通知 App 重新读一遍文件（数字格式/行数会变）
        self.path = None
        self._info = None
        self._hint = hint
        self.columns = []        # 这张表所有可选的列（读完文件才知道有哪些）
        self.key_index = None    # 匹配列；None = 自动（用识别到的姓名列）
        self.col_indexes = set() # 取值列（可多选）；空集合 = 让程序自动挑一列

        self.frame = tk.Frame(parent, bg=CARD_BG, highlightbackground=BORDER,
                              highlightthickness=1, bd=0)
        self.frame.configure(padx=0, pady=0)

        head = tk.Frame(self.frame, bg=CARD_BG)
        head.pack(fill="x", padx=16, pady=(14, 0))
        tk.Label(head, text=f"{index}", bg=CARD_BG, fg=ACCENT,
                 font=(FONT, 11, "bold")).pack(side="left")
        tk.Label(head, text=title, bg=CARD_BG, fg=TEXT,
                 font=(FONT, 11, "bold")).pack(side="left", padx=(6, 0))

        self.btn = tk.Button(self.frame, text="选择文件", command=self.on_pick_click,
                             bg="#EEF3FE", fg=ACCENT, activebackground="#DDE8FD",
                             activeforeground=ACCENT_DARK, relief="flat", bd=0,
                             font=(FONT, 9), cursor="hand2", padx=14, pady=5)
        self.btn.pack(anchor="w", padx=16, pady=(10, 0))

        self.name_lbl = tk.Label(self.frame, text="还没有选择文件", bg=CARD_BG, fg=MUTED,
                                 font=(FONT, 10), anchor="w", justify="left", wraplength=290)
        self.name_lbl.pack(fill="x", padx=16, pady=(10, 0))

        # 匹配列：拿哪一列和另一张表对齐。默认姓名，可换成学号 / 身份证号 / 工号……
        self.key_row = tk.Frame(self.frame, bg=CARD_BG)
        self.key_row.pack(fill="x", padx=16, pady=(8, 0))
        tk.Label(self.key_row, text="匹配列", bg=CARD_BG, fg=MUTED,
                 font=(FONT, 9)).pack(side="left")
        self.key_btn = tk.Label(self.key_row, text="—", bg="#F1F5FC", fg=ACCENT,
                                font=(FONT, 9), padx=8, pady=2, cursor="hand2")
        self.key_btn.pack(side="left", padx=(6, 0))
        self.key_btn.bind("<Button-1>", self._show_key_menu)

        # 取值列：点一下弹出这张表的所有列，自己选要哪一列（表里同时有身高/体重/性别时靠它）
        self.col_row = tk.Frame(self.frame, bg=CARD_BG)
        self.col_row.pack(fill="x", padx=16, pady=(6, 0))
        tk.Label(self.col_row, text="取值列", bg=CARD_BG, fg=MUTED,
                 font=(FONT, 9)).pack(side="left")
        self.col_btn = tk.Label(self.col_row, text="—", bg="#F1F5FC", fg=ACCENT,
                                font=(FONT, 9), padx=8, pady=2, cursor="hand2")
        self.col_btn.pack(side="left", padx=(6, 0))
        self.col_btn.bind("<Button-1>", self._show_col_menu)

        self.info_lbl = tk.Label(self.frame, text=hint, bg=CARD_BG, fg=MUTED,
                                 font=(FONT, 9), anchor="w", justify="left", wraplength=290)
        self.info_lbl.pack(fill="x", padx=16, pady=(6, 14))

    def on_pick_click(self):
        self.on_pick(self)

    # -------------------------------------------------- 匹配列
    def get_key(self):
        """用户选的匹配列；None = 自动（姓名列）。"""
        return self.key_index

    def _effective_key(self):
        """实际生效的匹配列：手动选的 > 自动识别到的姓名列。"""
        if self.key_index is not None:
            return self.key_index
        return (self._info or {}).get("key_col_index")

    def get_key_name(self):
        """当前匹配列的名字（"姓名"/"学号"/"身份证号"）。"""
        j = self._effective_key()
        if j is not None and j < len(self.columns):
            return self.columns[j]["name"]
        return (self._info or {}).get("key_name") or "匹配列"

    def _sync_key_btn(self):
        if self.key_index is not None and self.key_index < len(self.columns):
            txt = self.columns[self.key_index]["name"]
        elif self.columns:
            nm = (self._info or {}).get("key_name") or "自动"
            txt = f"{nm}"
        else:
            txt = "—"
        self.key_btn.config(text=f"{txt} ▾")

    def _show_key_menu(self, event=None):
        """点「匹配列」弹出本表所有列：按姓名匹配之外，还可以按学号/身份证号匹配。"""
        if not self.path or not self.columns:
            return
        m = tk.Menu(self.frame, tearoff=0, bg=CARD_BG, fg=TEXT, bd=0, relief="flat",
                    activebackground="#EEF3FE", activeforeground=ACCENT, font=(FONT, 9))
        m.add_command(label="自动识别（推荐：姓名列）", command=lambda: self._pick_key(None))
        m.add_separator()
        for c in self.columns:
            if c["is_name"]:
                tag = "姓名列，推荐"
            elif c["numeric"] and c["numeric"] >= c["filled"] * 0.8:
                tag = f"{c['numeric']} 行是数字，适合编号"
            else:
                tag = f"{c['filled']} 行有内容"
            m.add_command(label=f"{c['letter']}　{c['name']}　（{tag}）",
                          command=lambda i=c["index"]: self._pick_key(i))
        try:
            m.tk_popup(self.key_btn.winfo_rootx(),
                       self.key_btn.winfo_rooty() + self.key_btn.winfo_height())
        finally:
            m.grab_release()

    def _pick_key(self, index):
        self.key_index = index
        if index is not None and index in self.col_indexes:
            self.col_indexes = set()   # 取值列不能和匹配列同一列，让取值列回到自动
        self._sync_key_btn()
        self._sync_col_btn()
        if self.on_change:
            self.on_change(self)
        else:
            self._render_info()

    # -------------------------------------------------- 取值列
    def get_cols(self):
        """用户勾选的取值列（升序列号列表）；None = 让程序自动挑。"""
        return sorted(self.col_indexes) if self.col_indexes else None

    def get_labels(self):
        """当前取值列的简称列表（'身高'/'体重'），给结果里的文案用。"""
        if self.col_indexes:
            return [mx.short_label(self.columns[j]["name"])
                    for j in sorted(self.col_indexes) if j < len(self.columns)]
        return [(self._info or {}).get("label") or "数值"]

    def get_value_names_map(self):
        """{列号: 列名}，按当前生效的取值列来（自动时用识别结果）。"""
        info = self._info or {}
        cols = self.get_cols()
        if cols is None:
            cols = info.get("value_cols") or []
            names = info.get("value_names") or []
        else:
            names = [self.columns[j]["name"] if j < len(self.columns) else f"第{j + 1}列"
                     for j in cols]
        return dict(zip(cols, names))

    def _sync_col_btn(self):
        if self.col_indexes:
            js = sorted(self.col_indexes)
            if len(js) == 1 and js[0] < len(self.columns):
                txt = self.columns[js[0]]["name"]
            else:
                txt = f"已选 {len(js)} 列"
        elif self.columns:
            txt = "自动"
        else:
            txt = "—"
        self.col_btn.config(text=f"{txt} ▾")

    def _show_col_menu(self, event=None):
        """
        点"取值列"弹出本表所有列：
        - 单击一项 = 勾上 / 取消勾选（可以勾多列，菜单会关，再点一次继续勾）；
        - 「全部列都带上」一键全选（匹配列、整列空的列除外）。
        数字列写进结果是数字，文字列（姓名/出生地/性别…）原样带过来。
        """
        if not self.path or not self.columns:
            return
        key_j = self._effective_key()
        m = tk.Menu(self.frame, tearoff=0, bg=CARD_BG, fg=TEXT, bd=0, relief="flat",
                    activebackground="#EEF3FE", activeforeground=ACCENT, font=(FONT, 9))
        m.add_command(label="自动识别（默认挑一列）", command=lambda: self._pick_cols(None))
        m.add_command(label="全部列都带上（除匹配列/空列）",
                      command=lambda: self._pick_cols("all"))
        m.add_separator()
        for c in self.columns:
            if c["index"] == key_j:
                m.add_command(label=f"　　{c['letter']}　{c['name']}　（匹配列，不能选）",
                              state="disabled")
            elif c["filled"] == 0:
                m.add_command(label=f"　　{c['letter']}　{c['name']}　（整列空，带不进来）",
                              state="disabled")
            else:
                tick = "✓ " if c["index"] in self.col_indexes else "　　"
                # is_text 由 merge_excel.value_col_kind 统一判定（编号列也算文本）
                tag = ("文字/编号列，原样保留" if c.get("is_text")
                       else f"{c['numeric']} 个数字")
                m.add_command(label=f"{tick}{c['letter']}　{c['name']}　（{tag}）",
                              command=lambda i=c["index"]: self._toggle_col(i))
        try:
            m.tk_popup(self.col_btn.winfo_rootx(),
                       self.col_btn.winfo_rooty() + self.col_btn.winfo_height())
        finally:
            m.grab_release()

    def _toggle_col(self, index):
        """勾上 / 取消一个取值列（多选）。"""
        if index in self.col_indexes:
            self.col_indexes.discard(index)
        else:
            self.col_indexes.add(index)
        self._sync_col_btn()
        if self.on_change:
            self.on_change(self)
        else:
            self._render_info()

    def _pick_cols(self, which):
        """which=None 清空回自动；which='all' 全选（匹配列和整列空的列除外）。"""
        if which == "all":
            key_j = self._effective_key()
            self.col_indexes = {c["index"] for c in self.columns
                                if c["index"] != key_j and c["filled"] > 0}
        else:
            self.col_indexes = set()
        self._sync_col_btn()
        if self.on_change:
            self.on_change(self)
        else:
            self._render_info()

    def _render_info(self):
        """按"当前选的匹配列 / 取值列"重新生成识别信息那一段文字。"""
        if not self.path:
            self.info_lbl.config(text=self._hint, fg=MUTED)
            return
        info = self._info or {}
        folder = os.path.dirname(self.path) or "（当前文件夹）"

        kj = self._effective_key()
        if kj is not None and kj < len(self.columns):
            c = self.columns[kj]
            key_txt = (f"匹配：{c['letter']} 列「{c['name']}」· {c['filled']} 行"
                       f"（{'手动选' if self.key_index is not None else '自动'}）")
        else:
            key_txt = (f"匹配：{info.get('key_col', '?')} 列「{info.get('key_name', '')}」"
                       f"· {info.get('key_filled', 0)} 行（自动）")
        if info.get("skipped"):
            key_txt += f"，另有 {info['skipped']} 行空号已跳过"

        if self.col_indexes:
            js = sorted(self.col_indexes)
            letters = "、".join(self.columns[j]["letter"] for j in js if j < len(self.columns))
            names = "、".join(mx.short_label(self.columns[j]["name"])
                              for j in js if j < len(self.columns))
            col_txt = f"取值：{letters} 列「{names}」· 共 {len(js)} 列（手动选）"
        else:
            col_txt = (f"取值：{info.get('value_cols_str', '?')} 列"
                       f"「{'、'.join(mx.short_label(n) for n in info.get('value_names', []))}」"
                       f"· {info.get('count', 0)} 行（自动）")

        txt = (f"{folder}\n"
               f"识别：表头第 {info.get('header_row', '?')} 行 · 共 {len(self.columns)} 列\n"
               f"{key_txt}\n{col_txt}")
        if info.get("unit_note"):
            txt += f"\n{info['unit_note']}"
        if info.get("id_note"):
            txt += f"\n⚠ {info['id_note']}"
        if info.get("guess_note"):
            txt += f"\n⚠ {info['guess_note']}"
        if info.get("key_note"):
            txt += f"\n⚠ {info['key_note']}"
        self.info_lbl.config(text=txt, fg=MUTED)

    def set_file(self, path, info=None, error=None, keep=False):
        self.path = path
        self._info = info or {}
        self.columns = (info or {}).get("columns") or []
        if not keep:                  # 换了文件就重置列选择；只是重读时保留用户的选择
            self.col_indexes = set()
            self.key_index = None
        self._sync_key_btn()
        self._sync_col_btn()
        base = os.path.basename(path)
        folder = os.path.dirname(path)
        self.name_lbl.config(text=base, fg=TEXT, font=(FONT, 10, "bold"))
        if error:
            self.columns = []
            self._sync_key_btn()
            self._sync_col_btn()
            self.info_lbl.config(text=f"⚠ {error}", fg=WARN_FG)
            return
        if info:
            self._render_info()
        else:
            self.info_lbl.config(text=folder, fg=MUTED)

    def clear(self):
        self.path = None
        self._info = None
        self.columns = []
        self.col_indexes = set()
        self.key_index = None
        self._sync_key_btn()
        self._sync_col_btn()
        self.name_lbl.config(text="还没有选择文件", fg=MUTED, font=(FONT, 10))
        self.info_lbl.config(text=self._hint, fg=MUTED)


class App:
    def __init__(self, root, preset=()):
        self.root = root
        self.busy = False
        self.last_output = None
        self._pending = None
        self._drop_ok = False
        self._drop_hwnds = set()     # 已经注册过拖拽的窗口句柄
        self._drop_refs = []         # 窗口过程回调的常驻引用（不能丢，丢了会崩）
        self._drops = deque()        # 待处理的拖放：窗口过程只往这里塞，绝不碰 Tk
        self._poll()

        root.title(f"{APP_TITLE} v1.0")
        root.configure(bg=BG)
        root.geometry("780x690")
        root.minsize(720, 650)
        try:
            root.iconbitmap(default=self._icon_path())
        except Exception:
            pass

        self._build()

        # 拖到 exe 图标上的文件（命令行参数）直接填进来
        if preset:
            self.accept_files(preset)

    # ------------------------------------------------ 界面
    def _icon_path(self):
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        return os.path.join(base, "app.ico")

    def _build(self):
        head = tk.Frame(self.root, bg=CARD_BG, highlightbackground=BORDER, highlightthickness=0)
        head.pack(fill="x")
        tk.Label(head, text=APP_TITLE, bg=CARD_BG, fg=TEXT,
                 font=(FONT, 15, "bold")).pack(anchor="w", padx=22, pady=(16, 0))
        tk.Label(head, text="按同一列对齐两张表（默认姓名，也可换成学号 / 身份证号），再各选取值列拼成一张表 —— 数字列、文字列都能带",
                 bg=CARD_BG, fg=MUTED, font=(FONT, 9)).pack(anchor="w", padx=22, pady=(2, 14))
        tk.Frame(head, bg=BORDER, height=1).pack(fill="x")

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=20, pady=16)

        cards = tk.Frame(body, bg=BG)
        cards.pack(fill="x")
        cards.columnconfigure(0, weight=1, uniform="c")
        cards.columnconfigure(1, weight=1, uniform="c")

        self.card_h = Card(cards, "①", "表一", "把文件拖到这张卡片上，或点「选择文件」",
                           lambda c: self.pick(c, "height"), on_change=self.reload)
        self.card_h.frame.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        self.card_a = Card(cards, "②", "表二", "把文件拖到这张卡片上，或点「选择文件」",
                           lambda c: self.pick(c, "age"), on_change=self.reload)
        self.card_a.frame.grid(row=0, column=1, sticky="nsew", padx=(7, 0))

        mid = tk.Frame(body, bg=BG)
        mid.pack(fill="x", pady=(8, 0))
        tk.Button(mid, text="⇄  交换左右两个表", command=self.swap, bg=BG, fg=MUTED,
                  activebackground=BG, activeforeground=ACCENT, relief="flat", bd=0,
                  font=(FONT, 9), cursor="hand2").pack()

        # 输出位置
        out_row = tk.Frame(body, bg=BG)
        out_row.pack(fill="x", pady=(10, 0))
        tk.Label(out_row, text="输出到", bg=BG, fg=TEXT, font=(FONT, 9)).pack(side="left")
        self.out_var = tk.StringVar(value="")
        self.out_entry = tk.Entry(out_row, textvariable=self.out_var, font=(FONT, 9),
                                  bg=CARD_BG, fg=MUTED, relief="flat", bd=0,
                                  highlightthickness=1, highlightbackground=BORDER,
                                  highlightcolor=BORDER)
        self.out_entry.pack(side="left", fill="x", expand=True, padx=8, ipady=5)
        tk.Button(out_row, text="更改", command=self.pick_output, bg=BG, fg=ACCENT,
                  activebackground=BG, activeforeground=ACCENT_DARK, relief="flat", bd=0,
                  font=(FONT, 9), cursor="hand2").pack(side="left")

        # 主按钮
        self.go_btn = tk.Button(body, text="开始合并", command=self.start,
                                bg=ACCENT, fg="white", activebackground=ACCENT_DARK,
                                activeforeground="white", relief="flat", bd=0,
                                font=(FONT, 11, "bold"), cursor="hand2", pady=9)
        self.go_btn.pack(fill="x", pady=(12, 0))

        # 结果区
        res_wrap = tk.Frame(body, bg=CARD_BG, highlightbackground=BORDER, highlightthickness=1)
        res_wrap.pack(fill="both", expand=True, pady=(12, 0))
        self.text = tk.Text(res_wrap, height=8, bg=CARD_BG, fg=TEXT, relief="flat", bd=0,
                            font=(FONT, 9), padx=14, pady=10, wrap="word",
                            insertwidth=0, cursor="arrow")
        self.text.pack(fill="both", expand=True)
        self.text.tag_config("ok", foreground=OK_FG)
        self.text.tag_config("warn", foreground=WARN_FG)
        self.text.tag_config("muted", foreground=MUTED)
        self.text.tag_config("big", font=(FONT, 10, "bold"))
        self.text.config(state="disabled")
        self._hint_text()

        # 底部
        foot = tk.Frame(body, bg=BG)
        foot.pack(fill="x", pady=(10, 0))
        self.open_btn = tk.Button(foot, text="打开结果文件", command=self.open_result,
                                  bg="#EEF3FE", fg=ACCENT, activebackground="#DDE8FD",
                                  relief="flat", bd=0, font=(FONT, 9), cursor="hand2",
                                  padx=14, pady=6, state="disabled")
        self.open_btn.pack(side="left")
        self.folder_btn = tk.Button(foot, text="打开文件夹", command=self.open_folder,
                                    bg=BG, fg=MUTED, activebackground=BG, relief="flat",
                                    bd=0, font=(FONT, 9), cursor="hand2", padx=8)
        self.folder_btn.pack(side="left", padx=6)
        self.tip_lbl = tk.Label(foot, text="支持 .xlsx / .xlsm　·　文件拖到对应卡片上",
                                bg=BG, fg=MUTED, font=(FONT, 8))
        self.tip_lbl.pack(side="right")

    # ------------------------------------------------ 拖拽
    def enable_drop(self):
        """
        Windows 原生拖拽（WM_DROPFILES）。

        两个坑（2026-10-30 踩过，别再踩）：
        1) 参数类型必须显式声明。不声明的函数，ctypes 会把 HWND 当 32 位 int 传，
           64 位下指针被截断，DragAcceptFiles 实际没生效 —— 表现就是"拖不进来"。
        2) 光注册顶层窗口不够。鼠标松手处命中的是最里层的 TkChild（某张卡片、
           某个标签），消息只会投给那个窗口。所以要把顶层窗口 + 全部子窗口
           都注册并且都挂上自己的窗口过程。
        """
        self._drop_ok = False
        try:
            import ctypes
            from ctypes import wintypes

            user32 = ctypes.windll.user32
            shell32 = ctypes.windll.shell32
            WM_DROPFILES = 0x0233
            GWLP_WNDPROC = -4

            if ctypes.sizeof(ctypes.c_void_p) == 8:
                SetWindowLongPtr = user32.SetWindowLongPtrW
                GetWindowLongPtr = user32.GetWindowLongPtrW
            else:
                SetWindowLongPtr = user32.SetWindowLongW
                GetWindowLongPtr = user32.GetWindowLongW
            SetWindowLongPtr.restype = ctypes.c_ssize_t
            SetWindowLongPtr.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_ssize_t]
            GetWindowLongPtr.restype = ctypes.c_ssize_t
            GetWindowLongPtr.argtypes = [wintypes.HWND, ctypes.c_int]

            # ---- 坑 1：所有用到的函数都要声明参数类型 ----
            shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
            shell32.DragAcceptFiles.restype = None
            shell32.DragQueryFileW.argtypes = [wintypes.HANDLE, wintypes.UINT,
                                               wintypes.LPWSTR, wintypes.UINT]
            shell32.DragQueryFileW.restype = wintypes.UINT
            shell32.DragQueryPoint.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.POINT)]
            shell32.DragQueryPoint.restype = wintypes.BOOL
            shell32.DragFinish.argtypes = [wintypes.HANDLE]
            shell32.DragFinish.restype = None
            user32.ClientToScreen.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
            user32.ClientToScreen.restype = wintypes.BOOL
            user32.GetParent.argtypes = [wintypes.HWND]
            user32.GetParent.restype = wintypes.HWND
            user32.EnumChildWindows.restype = wintypes.BOOL

            # 回调有两种签名，必须分开声明，不能混用：
            #   窗口过程 WNDPROC   = LRESULT (HWND, UINT, WPARAM, LPARAM)
            #   枚举回调 WNDENUMPROC = BOOL    (HWND, LPARAM)
            WNDPROC = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, wintypes.HWND, ctypes.c_uint,
                                         wintypes.WPARAM, wintypes.LPARAM)
            WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
            user32.EnumChildWindows.argtypes = [wintypes.HWND, WNDENUMPROC, wintypes.LPARAM]
            CallWindowProc = user32.CallWindowProcW
            CallWindowProc.restype = ctypes.c_ssize_t
            CallWindowProc.argtypes = [ctypes.c_ssize_t, wintypes.HWND, ctypes.c_uint,
                                       wintypes.WPARAM, wintypes.LPARAM]

            def handle_drop(hdrop, h):
                """
                收到拖放：只做"取文件名 + 取松手坐标"这两件纯 Windows 的事，
                然后立刻返回。真正的界面处理交给主线程的 _poll()。

                ★ 为什么不能在这里直接改界面（2026-10-30 第二次踩坑）★
                这个函数是被 Windows 的窗口过程调起来的，而窗口过程又是在 Tk 的
                事件循环内部（Tcl_DoOneEvent）被调起来的 —— 此刻 Tcl 正占着栈、
                Python 的 GIL 处于"已释放"状态。在这里动任何一个 Tk 控件
                （config / winfo_containing / 甚至 root.after）都会二次进入 Tcl，
                Python 运行时会直接致命错误退出：
                    Fatal Python error: PyEval_RestoreThread: ... the GIL is released
                打包成 exe 后没有控制台，表现就是"文件往界面上一拖，窗口瞬间消失"。
                所以：窗口过程里一行 Tk 代码都不能有。
                """
                count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                files, buf = [], ctypes.create_unicode_buffer(1024)
                for i in range(count):
                    if shell32.DragQueryFileW(hdrop, i, buf, 1024):
                        files.append(buf.value)

                # 松手位置：必须在 DragFinish 之前问，之后 hdrop 就失效了。
                # 坐标是相对"收到消息的那个窗口"的，所以要用 h 换算成屏幕坐标，
                # 这样等主线程处理时，鼠标早就移开了也还能判断落在哪张卡片上。
                sx = sy = None
                try:
                    pt = wintypes.POINT()
                    if shell32.DragQueryPoint(hdrop, ctypes.byref(pt)) and \
                            user32.ClientToScreen(h, ctypes.byref(pt)):
                        sx, sy = pt.x, pt.y
                except Exception:
                    pass

                shell32.DragFinish(hdrop)

                if files:
                    self._drops.append((files, sx, sy))   # deque.append 本身是原子的

            # 回调对象必须常驻（被垃圾回收会导致程序崩溃），统一存起来
            keep = []

            def make_proc(orig):
                def proc(h, msg, wp, lp):
                    if msg == WM_DROPFILES:
                        try:
                            handle_drop(wp, h)
                        except Exception:
                            pass
                        return 0
                    return CallWindowProc(orig, h, msg, wp, lp)
                obj = WNDPROC(proc)
                keep.append(obj)          # 防止被回收
                return obj

            # ---- 坑 2：顶层窗口 + 所有子窗口，全部注册 ----
            top = self.root.winfo_id()                       # Tk 自己的窗口
            wrapper = user32.GetParent(top) or top            # 带标题栏的外层窗口
            targets = [wrapper, top]

            children = []

            def collect(h, lp):
                children.append(h)
                return True

            cb = WNDENUMPROC(collect)   # 枚举回调签名固定是 (HWND, LPARAM) -> BOOL
            keep.append(cb)
            user32.EnumChildWindows(wrapper, cb, 0)

            for h in children:
                if h not in targets:
                    targets.append(h)

            done = 0
            for h in targets:
                if h in self._drop_hwnds:      # 已经挂过的不重复挂（本函数会被调用多次）
                    continue
                try:
                    orig = GetWindowLongPtr(h, GWLP_WNDPROC)
                    obj = make_proc(orig)
                    SetWindowLongPtr(h, GWLP_WNDPROC, ctypes.cast(obj, ctypes.c_void_p).value)
                    shell32.DragAcceptFiles(h, True)
                    self._drop_hwnds.add(h)
                    done += 1
                except Exception:
                    continue

            self._drop_refs.extend(keep)   # 只追加、绝不覆盖！
            # ↑ 这里曾经写成 self._drop_refs = keep，第二次调用时把第一次的回调引用
            #   丢掉，窗口过程指针悬空，一有消息就整程序崩溃（界面直接消失）。
            _DROP_KEEPALIVE.extend(keep)   # 再加一道模块级保险
            self._drop_ok = bool(self._drop_hwnds)
        except Exception:
            self._drop_ok = False

        # 拖拽没装上就在角落提示一句，别让人一直拖不进去还以为程序坏了
        if not self._drop_ok and getattr(self, "tip_lbl", None) is not None:
            self.tip_lbl.config(text="拖拽不可用，请用「选择文件」", fg=WARN_FG)

    # ------------------------------------------------ 文件
    def pick(self, card, kind):
        path = filedialog.askopenfilename(
            title=f"选择{'身高' if kind == 'height' else '年龄'}表",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if path:
            self.load_into(card, path)

    def load_into(self, card, path):
        if not path.lower().endswith(VALID_EXT):
            messagebox.showwarning("格式不支持",
                                   f"{os.path.basename(path)}\n\n只支持 .xlsx / .xlsm。\n"
                                   "老的 .xls 请先用 Excel 另存为 .xlsx。")
            return
        kind = "height" if card is self.card_h else "age"
        try:
            _, info = mx.read_table(path, kind)
        except Exception as e:
            card.set_file(path, error=f"读取失败：{e}")
            self._sync_output()
            return
        if info.get("error"):
            card.set_file(path, error=info["error"])
        else:
            card.set_file(path, info=info)
        self._sync_output()

    def reload(self, card):
        """卡片上换了匹配列 / 取值列之后，按新选择重读一遍（行数、数字格式都会变）。"""
        if not card.path:
            return
        kind = "height" if card is self.card_h else "age"
        try:
            _, info = mx.read_table(card.path, kind, card.get_cols(), card.get_key())
        except Exception as e:
            card.set_file(card.path, error=f"读取失败：{e}", keep=True)
            return
        if info.get("error"):
            # 组合不合法（比如取值列=匹配列）：提示一下就好，别把用户的选择清掉
            card.info_lbl.config(text=f"⚠ {info['error']}", fg=WARN_FG)
            return
        card.set_file(card.path, info=info, keep=True)

    def _card_at(self, screen_x, screen_y):
        """
        屏幕坐标 -> 是哪张卡片；不在这两张卡片上就返回 None。
        拖拽时用它实现"文件拖到哪张卡片，就放进哪张"。
        """
        try:
            widget = self.root.winfo_containing(screen_x, screen_y)
        except Exception:
            return None
        # 命中的是卡片内部的某个控件（标签/按钮），要一层层往上找，看有没有碰到卡片边框
        while widget is not None:
            if widget is self.card_h.frame:
                return self.card_h
            if widget is self.card_a.frame:
                return self.card_a
            widget = getattr(widget, "master", None)
        return None

    def accept_files(self, paths, target=None):
        """
        把拖进来（或作为 exe 参数传进来）的文件放进卡片。

        target：松手时鼠标所在的卡片，None 表示没落在任何一张卡片上。
        ——不再读内容猜"这是身高表还是年龄表"，只认用户把文件拖到了哪儿。
        """
        todo = [p for p in paths if p.lower().endswith(VALID_EXT)]
        bad = [p for p in paths if not p.lower().endswith(VALID_EXT)]
        if bad:
            messagebox.showwarning("格式不支持",
                                   f"{os.path.basename(bad[0])}\n\n只支持 .xlsx / .xlsm。\n"
                                   "老的 .xls 请先用 Excel 另存为 .xlsx。")
        if not todo:
            return

        # 情况一：拖到了具体某张卡片上 —— 就放这一张（会覆盖这张卡片原来的文件）
        if target is not None:
            self.load_into(target, todo[0])
            spare = self.card_a if target is self.card_h else self.card_h
            for p in todo[1:]:
                if spare.path is None:
                    self.load_into(spare, p)
                    break
            return

        # 情况二：拖在窗口空白处 —— 只填空位，从 ① 开始，不覆盖已有文件
        slots = [c for c in (self.card_h, self.card_a) if c.path is None]
        for p, card in zip(todo, slots):
            self.load_into(card, p)
        if len(todo) > len(slots):
            self.set_text([
                ("两个位置都已经有文件了，这次没有放进去。", "warn"),
                ("", "muted"),
                ("要替换的话，把文件直接拖到对应的卡片上（拖到哪张就替换哪张）。", "muted"),
            ])

    def swap(self):
        hp, ap = self.card_h.path, self.card_a.path
        if not hp and not ap:
            return
        self.card_h.clear()
        self.card_a.clear()
        if ap:
            self.load_into(self.card_h, ap)
        if hp:
            self.load_into(self.card_a, hp)
        self._sync_output()

    def _sync_output(self):
        base = self.card_h.path or self.card_a.path
        if base and not self.out_var.get().strip():
            folder = os.path.dirname(os.path.abspath(base))
            self.out_var.set(os.path.join(folder, "合并结果.xlsx"))

    def pick_output(self):
        initial = self.out_var.get().strip()
        path = filedialog.asksaveasfilename(
            title="结果保存为", defaultextension=".xlsx",
            initialdir=os.path.dirname(initial) if initial else None,
            initialfile=os.path.basename(initial) if initial else "合并结果.xlsx",
            filetypes=[("Excel 文件", "*.xlsx")])
        if path:
            self.out_var.set(path)

    # ------------------------------------------------ 合并
    def start(self):
        if self.busy:
            return
        if not self.card_h.path or not self.card_a.path:
            messagebox.showinfo("还差一个文件", "请把两张表都选上（各放一张卡片）。\n\n"
                                            "小技巧：把文件拖到「① 表一」和「② 表二」卡片上。")
            return
        out = self.out_var.get().strip()
        if not out:
            self._sync_output()
            out = self.out_var.get().strip()
        if not out.lower().endswith((".xlsx", ".xlsm")):
            out += ".xlsx"

        self.busy = True
        self.go_btn.config(text="正在合并…", bg=MUTED, state="disabled")
        self.set_text([("正在读取两个表格…", "muted")])

        # 界面线程里先把"按哪列匹配、取哪些列"问清楚，后台线程只管算
        h_cols, a_cols = self.card_h.get_cols(), self.card_a.get_cols()
        h_key, a_key = self.card_h.get_key(), self.card_a.get_key()
        la = "/".join(self.card_h.get_labels())
        lb = "/".join(self.card_a.get_labels())
        self._labels = (la, lb)
        self._key_name = self.card_h.get_key_name()
        # 空值提示要用"列号 -> 列名"，趁主线程先查好（后台线程不许碰控件）
        self._h_names_map = self.card_h.get_value_names_map()
        self._a_names_map = self.card_a.get_value_names_map()

        def work():
            # 后台线程只算数据，不碰任何界面控件；
            # 结果放进 _pending，由主线程的 _poll() 取走并刷新界面（线程安全）。
            try:
                hp, ap = self.card_h.path, self.card_a.path
                h_pairs, h_info = mx.read_table(hp, "height", h_cols, h_key)
                a_pairs, a_info = mx.read_table(ap, "age", a_cols, a_key)
                if h_info.get("error"):
                    raise RuntimeError(f"表①读取失败：{h_info['error']}")
                if a_info.get("error"):
                    raise RuntimeError(f"表②读取失败：{a_info['error']}")
                rows, stats = mx.merge(h_pairs, a_pairs, la, lb)
                mx.write_result(rows, stats, [h_info, a_info], out)
                self._pending = ("done", (rows, stats, out))
            except PermissionError:
                self._pending = ("fail", "写入失败：结果文件正被 Excel 打开。"
                                         "\n请先关闭「合并结果.xlsx」再试一次。")
            except Exception as e:
                self._pending = ("fail", f"{e}\n\n{traceback.format_exc()}")

        threading.Thread(target=work, daemon=True).start()

    def _poll(self):
        """
        主线程每 120ms 干两件事：
        1) 取走拖拽队列里的文件 —— 窗口过程只负责塞，界面一律在这里改；
        2) 检查后台合并线程的结果。
        """
        while self._drops:
            try:
                files, sx, sy = self._drops.popleft()
            except IndexError:
                break
            try:
                target = self._card_at(sx, sy) if sx is not None else None
                self.accept_files(files, target)
            except Exception:
                traceback.print_exc()   # 单个文件出问题不该拖垮整个程序

        if self._pending is not None:
            kind, payload = self._pending
            self._pending = None
            if kind == "done":
                self.done(*payload)
            else:
                self.fail(payload)
        self.root.after(120, self._poll)

    def done(self, rows, stats, out):
        self.busy = False
        self.go_btn.config(text="开始合并", bg=ACCENT, state="normal")
        self.last_output = out
        self.open_btn.config(state="normal")

        la, lb = getattr(self, "_labels", ("表①", "表②"))
        kn = getattr(self, "_key_name", "姓名")
        h_names = getattr(self, "_h_names_map", {})
        a_names = getattr(self, "_a_names_map", {})
        unit = "人" if kn in ("姓名", "名字", "学生姓名", "员工姓名") else "条"

        lines = [("合并完成", "big"),
                 (f"按「{kn}」对齐，共 {len(rows)} 条，两边都匹配上 {stats['matched']} 条", "ok")]
        if stats["only_height"]:
            lines.append((f"仅表①（{la}）有 · {len(stats['only_height'])} {unit}："
                          f"{'、'.join(stats['only_height'][:12])}"
                          f"{' 等' if len(stats['only_height']) > 12 else ''}", "warn"))
        if stats["only_age"]:
            lines.append((f"仅表②（{lb}）有 · {len(stats['only_age'])} {unit}："
                          f"{'、'.join(stats['only_age'][:12])}"
                          f"{' 等' if len(stats['only_age']) > 12 else ''}", "warn"))
        for col, raws in stats.get("empty_h", {}).items():
            nm = h_names.get(col, f"第{col + 1}列")
            lines.append((f"表①的「{nm}」为空：{'、'.join(raws[:12])}"
                          f"{' 等' if len(raws) > 12 else ''}", "warn"))
        for col, raws in stats.get("empty_a", {}).items():
            nm = a_names.get(col, f"第{col + 1}列")
            lines.append((f"表②的「{nm}」为空：{'、'.join(raws[:12])}"
                          f"{' 等' if len(raws) > 12 else ''}", "warn"))
        if stats["h_dups"] or stats["a_dups"]:
            lines.append((f"「{kn}」重复：表① {len(stats['h_dups'])} 条、表② {len(stats['a_dups'])} 条"
                          f"（已用 / 并列，详见「核对信息」页）", "warn"))
        lines.append((f"已保存：{out}", "muted"))
        lines.append(("对不上的记录、可疑的值都列在「核对信息」页里。", "muted"))
        self.set_text(lines)

    def fail(self, msg):
        self.busy = False
        self.go_btn.config(text="开始合并", bg=ACCENT, state="normal")
        self.set_text([("合并失败", "big"), (msg, "warn")])
        messagebox.showerror("合并失败", msg.split("\n")[0])

    # ------------------------------------------------ 结果区
    def _hint_text(self):
        self.set_text([
            ("准备好了就点「开始合并」。", "muted"),
            ("", "muted"),
            ("· 文件拖到哪张卡片，就当作哪个表（放反了点「⇄ 交换」）", "muted"),
            ("· 匹配列默认认姓名；两张表都选了学号/身份证号，就按号码对齐（不会因为同名同姓串行）", "muted"),
            ("· 取值列可以多选：点「取值列」逐个勾选，或直接选「全部列都带上」", "muted"),
            ("· 取值列数字、文字都行：身高/分数存成数字，姓名/出生地/性别原样带过来", "muted"),
            ("· 编号带前导零（0123）、长号码会原样保留，不会变成 123 或科学计数法", "muted"),
            ("· 表头不在第一行、姓名不在第一列，都能自动认", "muted"),
            ("· 「张 三」和「张三」算同一人；身份证尾号 x 和 X 也算同一个", "muted"),
            ("· 身高写成 175 / 180cm / 1.75米 都能识别（列名是身高时才换算）", "muted"),
            ("· 只在一边出现的记录不会丢，会单独列出来", "muted"),
        ])

    def set_text(self, lines):
        self.text.config(state="normal")
        self.text.delete("1.0", "end")
        for s, tag in lines:
            self.text.insert("end", s + "\n", tag)
        self.text.config(state="disabled")

    def open_result(self):
        if self.last_output and os.path.exists(self.last_output):
            os.startfile(self.last_output)

    def open_folder(self):
        base = self.last_output or self.out_var.get().strip() or self.card_h.path
        if not base:
            return
        folder = base if os.path.isdir(base) else os.path.dirname(base)
        if os.path.isdir(folder):
            os.startfile(folder)


def main():
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    preset = [p for p in sys.argv[1:] if os.path.isfile(p)]
    root = tk.Tk()
    app = App(root, preset)

    # 关键时序：Tk 是"延迟创建"窗口的，窗口还没映射出来时，卡片等控件的 HWND
    # 根本不存在，这时候去枚举子窗口会漏掉它们（拖拽就只对少数窗口生效）。
    # 所以先 update 一次，让窗口真正出现，再注册拖拽。
    root.update()
    app.enable_drop()
    # 兜底：万一还有后创建的窗口，400ms 后再补注册一次（enable_drop 是幂等的）
    root.after(400, app.enable_drop)

    root.mainloop()


if __name__ == "__main__":
    main()
