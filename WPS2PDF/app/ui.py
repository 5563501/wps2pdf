"""WPS 文档批量转 PDF —— 桌面界面。

所有像素尺寸都经 S() 按屏幕 DPI 缩放，保证 100%~200% 缩放下版式一致。
"""
from __future__ import annotations

import os
import queue
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, ttk

from . import config, formats, icons, paths, runner, scanner

# ---------------- 视觉规范 ----------------
BG = "#eef1f5"
CARD = "#ffffff"
BORDER = "#dfe3e9"
ACCENT = "#2563eb"
ACCENT_DARK = "#1d4ed8"
ACCENT_SOFT = "#eaf1ff"
TEXT = "#1c2330"
MUTED = "#78808f"
OK = "#12864b"
ERR = "#d0342c"
WARN = "#b45309"

FONT = "Microsoft YaHei UI"
F_TITLE = (FONT, 15, "bold")
F_SUB = (FONT, 9)
F_CARD = (FONT, 10, "bold")
F_BODY = (FONT, 10)
F_SMALL = (FONT, 9)
F_TINY = (FONT, 8)
F_MONO = ("Consolas", 9)

UI_SCALE = 1.0


def S(value: float) -> int:
    """按 DPI 缩放像素值。"""
    return int(round(value * UI_SCALE))


STATUS_TEXT = {
    "pending": "待转换",
    "running": "转换中…",
    "done": "已完成",
    "failed": "失败",
    "cancelled": "已跳过",
}


def shorten(text: str, limit: int = 46) -> str:
    return text if len(text) <= limit else text[: limit - 1] + "…"


class ScrollColumn(tk.Frame):
    """可滚动容器：内容超出高度时出现滚动条。"""

    def __init__(self, master, bg=BG):
        super().__init__(master, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0, takefocus=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self._on_scroll)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner.bind("<Configure>", self._sync)
        self.canvas.bind("<Configure>", self._resize)
        self.canvas.bind("<Enter>", lambda e: self.canvas.bind_all("<MouseWheel>", self._wheel))
        self.canvas.bind("<Leave>", lambda e: self.canvas.unbind_all("<MouseWheel>"))

    def _on_scroll(self, first, last):
        if float(first) <= 0.0 and float(last) >= 1.0:
            self.vsb.pack_forget()
        elif not self.vsb.winfo_ismapped():
            self.vsb.pack(side="right", fill="y")
        self.vsb.set(first, last)

    def _sync(self, _event=None):
        bbox = self.canvas.bbox("all")
        self.canvas.configure(scrollregion=bbox or (0, 0, 0, 0))

    def _resize(self, event):
        self.canvas.itemconfigure(self._win, width=event.width)

    def _wheel(self, event):
        bbox = self.canvas.bbox("all")
        if not bbox or bbox[3] <= self.canvas.winfo_height():
            return
        self.canvas.yview_scroll(int(-event.delta / 120), "units")


class Card(tk.Frame):
    def __init__(self, master, title: str, hint: str = "", pad_bottom: int = 12):
        super().__init__(master, bg=BG)
        self.box = tk.Frame(self, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        self.box.pack(fill="both", expand=True)
        head = tk.Frame(self.box, bg=CARD)
        head.pack(fill="x", padx=S(14), pady=(S(8), S(4)))
        bar = tk.Frame(head, bg=ACCENT, width=S(3), height=S(13))
        bar.pack(side="left", padx=(0, S(7)))
        bar.pack_propagate(False)
        tk.Label(head, text=title, bg=CARD, fg=TEXT, font=F_CARD).pack(side="left")
        if hint:
            tk.Label(head, text=hint, bg=CARD, fg=MUTED, font=F_TINY).pack(side="right")
        self.body = tk.Frame(self.box, bg=CARD)
        self.body.pack(fill="both", expand=True, padx=S(14), pady=(0, S(pad_bottom)))


class FlatEntry(tk.Frame):
    """带边框的输入框容器，统一外观。"""

    def __init__(self, master, textvariable, show="", height=None):
        super().__init__(master, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        self.entry = tk.Entry(self, textvariable=textvariable, bd=0, relief="flat",
                              bg="#fbfcfe", fg=TEXT, insertbackground=ACCENT,
                              font=F_BODY, highlightthickness=0, show=show, width=8)
        self.entry.pack(fill="both", expand=True, padx=S(8), pady=S(5))
        self.entry.bind("<FocusIn>", lambda e: self.configure(highlightbackground=ACCENT))
        self.entry.bind("<FocusOut>", lambda e: self.configure(highlightbackground=BORDER))


class DetailDialog(tk.Toplevel):
    def __init__(self, master, item: scanner.InputFile):
        super().__init__(master)
        self.title("转换详情")
        self.configure(bg=CARD)
        self.resizable(False, False)
        self.transient(master)
        pad = tk.Frame(self, bg=CARD, padx=S(22), pady=S(18))
        pad.pack(fill="both", expand=True)
        tk.Label(pad, text=item.name, bg=CARD, fg=TEXT, font=(FONT, 11, "bold"),
                 wraplength=S(520), justify="left").pack(anchor="w")
        rows = [
            ("状态", STATUS_TEXT.get(item.status, item.status)),
            ("源文件", item.path),
            ("输出文件", item.output or "—"),
            ("页数", str(item.pages) if item.pages else "—"),
        ]
        if item.status == "done":
            rows.append(("书签", f"{item.bookmarks} 条" if item.bookmarks else "无"))
            rows.append(("批注", f"{item.comments} 条" if item.comments else "无"))
        if item.error:
            rows.append(("失败原因", item.error))
        for key, value in rows:
            row = tk.Frame(pad, bg=CARD)
            row.pack(fill="x", pady=(S(8), 0), anchor="w")
            tk.Label(row, text=key, bg=CARD, fg=MUTED, font=F_SMALL, width=7,
                     anchor="w").pack(side="left", anchor="n")
            color = ERR if key == "失败原因" else TEXT
            tk.Label(row, text=value, bg=CARD, fg=color, font=F_SMALL, wraplength=S(470),
                     justify="left", anchor="w").pack(side="left", fill="x")
        if item.detail:
            tk.Label(pad, text=item.detail[:1200], bg="#f7f8fa", fg=MUTED, font=F_MONO,
                     wraplength=S(520), justify="left", anchor="w").pack(
                fill="x", pady=(S(10), 0), ipadx=S(8), ipady=S(6))
        btns = tk.Frame(pad, bg=CARD)
        btns.pack(fill="x", pady=(S(16), 0))
        if item.status == "failed":
            ttk.Button(btns, text="重试此文件", style="Primary.TButton",
                       command=lambda: (master.retry_single(item), self.destroy())).pack(side="right")
        ttk.Button(btns, text="关闭", style="Ghost.TButton",
                   command=self.destroy).pack(side="right", padx=(0, S(8)))
        self.bind("<Escape>", lambda e: self.destroy())
        self._place(master, 120)

    def _place(self, master, dy):
        self.update_idletasks()
        x = master.winfo_rootx() + (master.winfo_width() - self.winfo_width()) // 2
        y = master.winfo_rooty() + S(dy)
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()


class ResultDialog(tk.Toplevel):
    def __init__(self, master, ok: int, failed: int, seconds: float, out_dir: str,
                 cancelled: bool):
        super().__init__(master)
        self.title("转换完成")
        self.configure(bg=CARD)
        self.resizable(False, False)
        self.transient(master)
        box = tk.Frame(self, bg=CARD, padx=S(26), pady=S(20))
        box.pack(fill="both", expand=True)
        if cancelled:
            head, color, sub = "已停止转换", WARN, "已完成的文件已保存到输出目录。"
        elif failed == 0:
            head, color, sub = "转换完成", OK, "全部文件已成功转换为 PDF。"
        elif ok == 0:
            head, color, sub = "转换失败", ERR, "所有文件都未能转换，请查看失败原因。"
        else:
            head, color, sub = "转换完成（部分失败）", WARN, "部分文件转换失败，可单独重试。"
        tk.Label(box, text=head, bg=CARD, fg=color, font=(FONT, 14, "bold")).pack(anchor="w")
        tk.Label(box, text=sub, bg=CARD, fg=MUTED, font=F_SMALL).pack(anchor="w",
                                                                      pady=(S(4), S(14)))
        stats = tk.Frame(box, bg="#f7f9fc", highlightbackground=BORDER, highlightthickness=1)
        stats.pack(fill="x")
        for idx, (label, value, col) in enumerate((
                ("成功", str(ok), OK),
                ("失败", str(failed), ERR if failed else MUTED),
                ("用时", f"{seconds:.1f} 秒", TEXT))):
            cell = tk.Frame(stats, bg="#f7f9fc")
            cell.grid(row=0, column=idx, padx=S(26), pady=S(10))
            tk.Label(cell, text=value, bg="#f7f9fc", fg=col,
                     font=(FONT, 16, "bold")).pack()
            tk.Label(cell, text=label, bg="#f7f9fc", fg=MUTED, font=F_TINY).pack()
        btns = tk.Frame(box, bg=CARD)
        btns.pack(fill="x", pady=(S(18), 0))
        ttk.Button(btns, text="打开输出目录", style="Ghost.TButton",
                   command=lambda: open_folder(master.output_folder())).pack(side="left")
        ttk.Button(btns, text="关闭", style="Primary.TButton",
                   command=self.destroy).pack(side="right")
        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        x = master.winfo_rootx() + (master.winfo_width() - self.winfo_width()) // 2
        y = master.winfo_rooty() + S(160)
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.grab_set()


def open_folder(path: str) -> None:
    if not path or not os.path.isdir(path):
        messagebox.showwarning("提示", "目录不存在，可能已被移动或删除。")
        return
    try:
        os.startfile(path)  # noqa: S606
    except Exception as exc:  # noqa: BLE001
        messagebox.showerror("无法打开目录", str(exc))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        global UI_SCALE
        try:
            dpi = float(self.winfo_fpixels("1i"))
        except Exception:
            dpi = 96.0
        UI_SCALE = max(1.0, min(dpi / 96.0, 2.2))

        self.settings = config.load_settings()
        self.files: dict[str, scanner.InputFile] = {}
        self.order: list[str] = []
        self.events: queue.Queue = queue.Queue()
        self.batch: runner.BatchRunner | None = None
        self.busy = False
        self._pw_visible = False
        self.used_targets: set[str] = set()

        self.title("WPS 文档批量转 PDF")
        self.configure(bg=BG)
        self._set_icon()
        try:
            self.tk.call("tk", "scaling", float(self.winfo_fpixels("1i")) / 72.0)
        except Exception:
            pass
        self._init_style()
        self._build_header()
        self._build_footer()
        self._build_body()
        self._setup_window()
        self._load_settings_into_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(120, self._poll_events)
        self._refresh_summary()
        self._update_engine_hint()

    # ---------------- 初始化 ----------------
    def _set_icon(self) -> None:
        ico = paths.resource_path("assets", "app.ico")
        if os.path.exists(ico):
            try:
                self.iconbitmap(default=ico)
            except Exception:
                pass

    def _setup_window(self) -> None:
        want_w, want_h = S(1120), S(800)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(want_w, sw - S(40))
        h = min(want_h, sh - S(70))
        x = max((sw - w) // 2, 0)
        y = max((sh - h) // 2 - S(10), 0)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(min(S(980), w), min(S(660), h))

    def _init_style(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", font=F_BODY, background=BG, foreground=TEXT)
        style.configure("Primary.TButton", background=ACCENT, foreground="#ffffff",
                        bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT,
                        focuscolor=ACCENT, relief="flat", padding=(S(16), S(7)),
                        font=(FONT, 10, "bold"))
        style.map("Primary.TButton",
                  background=[("disabled", "#b9c6e4"), ("pressed", ACCENT_DARK),
                              ("active", ACCENT_DARK)],
                  lightcolor=[("pressed", ACCENT_DARK), ("active", ACCENT_DARK)],
                  darkcolor=[("pressed", ACCENT_DARK), ("active", ACCENT_DARK)],
                  bordercolor=[("disabled", "#b9c6e4"), ("pressed", ACCENT_DARK)])
        style.configure("Ghost.TButton", background="#f6f8fb", foreground=TEXT,
                        bordercolor="#d8dee7", lightcolor="#f6f8fb", darkcolor="#f6f8fb",
                        focuscolor="#f6f8fb", relief="solid", padding=(S(12), S(6)),
                        font=F_SMALL)
        style.map("Ghost.TButton",
                  background=[("active", "#eaeff6"), ("pressed", "#e0e6ef"),
                              ("disabled", "#f6f7f9")],
                  lightcolor=[("active", "#eaeff6"), ("pressed", "#e0e6ef")],
                  darkcolor=[("active", "#eaeff6"), ("pressed", "#e0e6ef")],
                  foreground=[("disabled", "#b6bcc6")],
                  bordercolor=[("active", "#c8d0dc")])
        style.configure("Card.TCheckbutton", background=CARD, foreground=TEXT,
                        font=F_BODY, padding=(0, S(3)), focuscolor=CARD)
        style.map("Card.TCheckbutton", background=[("active", CARD)],
                  foreground=[("disabled", MUTED)])
        style.configure("Card.TRadiobutton", background=CARD, foreground=TEXT,
                        font=F_BODY, padding=(0, S(3)), focuscolor=CARD)
        style.map("Card.TRadiobutton", background=[("active", CARD)])

        # 自绘指示器：clam 默认的复选框像叉号，容易误读
        size = S(15)
        self._img_cb_on = icons.checkbox(size, True)
        self._img_cb_off = icons.checkbox(size, False)
        self._img_rb_on = icons.radiobutton(size, True)
        self._img_rb_off = icons.radiobutton(size, False)
        style.element_create("Card.Check.indicator", "image", self._img_cb_off,
                             ("selected", self._img_cb_on), ("disabled", self._img_cb_off),
                             padding=(0, 0, S(7), 0))
        style.element_create("Card.Radio.indicator", "image", self._img_rb_off,
                             ("selected", self._img_rb_on), ("disabled", self._img_rb_off),
                             padding=(0, 0, S(7), 0))
        style.layout("Card.TCheckbutton", [
            ("Checkbutton.padding", {"sticky": "nswe", "children": [
                ("Card.Check.indicator", {"side": "left", "sticky": ""}),
                ("Checkbutton.focus", {"side": "left", "sticky": "", "children": [
                    ("Checkbutton.label", {"sticky": "nswe"})]})]})])
        style.layout("Card.TRadiobutton", [
            ("Radiobutton.padding", {"sticky": "nswe", "children": [
                ("Card.Radio.indicator", {"side": "left", "sticky": ""}),
                ("Radiobutton.focus", {"side": "left", "sticky": "", "children": [
                    ("Radiobutton.label", {"sticky": "nswe"})]})]})])
        style.configure("Card.TCombobox", fieldbackground="#fbfcfe", background=CARD,
                        bordercolor=BORDER, arrowcolor=MUTED, padding=S(4), font=F_SMALL)
        style.map("Card.TCombobox", fieldbackground=[("readonly", "#fbfcfe")],
                  bordercolor=[("focus", ACCENT)])
        style.configure("Accent.Horizontal.TProgressbar", troughcolor="#e7ebf1",
                        background=ACCENT, bordercolor="#e7ebf1", lightcolor=ACCENT,
                        darkcolor=ACCENT, thickness=S(7))
        style.configure("Vertical.TScrollbar", background="#cfd5de", troughcolor=CARD,
                        bordercolor=CARD, arrowcolor=MUTED, width=S(9))
        style.configure("Files.Treeview", background=CARD, fieldbackground=CARD,
                        foreground=TEXT, rowheight=S(29), borderwidth=0, font=F_SMALL)
        style.layout("Files.Treeview", [("Files.Treeview.treearea", {"sticky": "nswe"})])
        style.configure("Files.Treeview.Heading", background="#f7f9fc", foreground=MUTED,
                        font=(FONT, 9, "bold"), relief="flat", padding=(S(8), S(6)))
        style.map("Files.Treeview.Heading", background=[("active", "#eef1f6")])
        style.map("Files.Treeview", background=[("selected", ACCENT_SOFT)],
                  foreground=[("selected", ACCENT_DARK)])

    def _build_header(self) -> None:
        hdr = tk.Frame(self, bg=CARD, height=S(58))
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        left = tk.Frame(hdr, bg=CARD)
        left.pack(side="left", padx=S(18), pady=S(8))
        tk.Label(left, text="PDF", bg=ACCENT, fg="#ffffff", font=(FONT, 12, "bold"),
                 width=4, height=2).pack(side="left", padx=(0, S(12)))
        texts = tk.Frame(left, bg=CARD)
        texts.pack(side="left")
        tk.Label(texts, text="WPS 文档批量转 PDF", bg=CARD, fg=TEXT,
                 font=F_TITLE).pack(anchor="w")
        tk.Label(texts, text="支持 docx / wps / et / dps 等格式，批量转换并统一设置安全权限",
                 bg=CARD, fg=MUTED, font=F_SUB).pack(anchor="w", pady=(S(2), 0))

        right = tk.Frame(hdr, bg=CARD)
        right.pack(side="right", padx=S(18))
        self.engine_chip = tk.Label(right, text="检测中…", bg="#f1f5f9", fg=MUTED,
                                    font=F_TINY, padx=S(9), pady=S(4))
        self.engine_chip.pack(side="right", padx=(S(10), 0))
        self.engine_var = tk.StringVar(value="自动（优先 WPS）")
        ttk.Combobox(right, textvariable=self.engine_var, state="readonly",
                     style="Card.TCombobox", width=16,
                     values=["自动（优先 WPS）", "WPS Office", "Microsoft Office"]).pack(side="right")
        tk.Label(right, text="转换引擎", bg=CARD, fg=MUTED, font=F_TINY).pack(
            side="right", padx=(0, S(8)))
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

    def _build_body(self) -> None:
        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True, padx=S(12), pady=S(8))
        body.grid_columnconfigure(0, weight=1)
        body.grid_columnconfigure(1, weight=0, minsize=S(418))
        body.grid_rowconfigure(1, weight=1)

        self._build_output_strip(body)
        self._build_input_card(body)
        self.right_col = ScrollColumn(body, BG)
        self.right_col.grid(row=1, column=1, sticky="nsew", padx=(S(10), 0))
        self.right_col.inner.grid_columnconfigure(0, weight=1)
        self._build_keep_card(self.right_col.inner)
        self._build_security_card(self.right_col.inner)

    # --- 输入设置 ---
    def _build_input_card(self, parent) -> None:
        card = Card(parent, "输入设置", "预览待转换文件")
        card.grid(row=1, column=0, sticky="nsew")
        bar = tk.Frame(card.body, bg=CARD)
        bar.pack(fill="x", pady=(0, S(8)))
        ttk.Button(bar, text="＋ 添加文件", style="Primary.TButton",
                   command=self.add_files).pack(side="left")
        ttk.Button(bar, text="添加文件夹", style="Ghost.TButton",
                   command=self.add_folder).pack(side="left", padx=(S(8), 0))
        self.recursive_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(bar, text="包含子文件夹", variable=self.recursive_var,
                        style="Card.TCheckbutton").pack(side="right")

        table = tk.Frame(card.body, bg=CARD)
        table.pack(fill="both", expand=True)
        cols = ("idx", "name", "type", "size", "status")
        self.tree = ttk.Treeview(table, columns=cols, show="headings",
                                 style="Files.Treeview", selectmode="extended")
        for key, label, width, anchor, stretch in (
                ("idx", "#", 34, "center", False),
                ("name", "文件名", 180, "w", True),
                ("type", "格式", 90, "w", False),
                ("size", "大小", 64, "e", False),
                ("status", "状态", 72, "center", False)):
            self.tree.heading(key, text=label, anchor=anchor)
            self.tree.column(key, width=S(width), minwidth=S(width if not stretch else 130),
                             anchor=anchor, stretch=stretch)
        vsb = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.tag_configure("odd", background="#fbfcfe")
        self.tree.tag_configure("even", background=CARD)
        self.tree.tag_configure("st_running", foreground=ACCENT)
        self.tree.tag_configure("st_done", foreground=OK)
        self.tree.tag_configure("st_failed", foreground=ERR)
        self.tree.tag_configure("st_cancelled", foreground=MUTED)
        self.tree.bind("<Double-1>", self._show_detail)
        self.tree.bind("<Delete>", lambda e: self.remove_selected())
        self.tree.bind("<Button-3>", self._popup_menu)

        self.menu = tk.Menu(self, tearoff=0, bg=CARD, fg=TEXT, font=F_SMALL,
                            activebackground=ACCENT_SOFT, activeforeground=ACCENT_DARK, bd=0)
        self.menu.add_command(label="查看详情", command=self._show_detail)
        self.menu.add_command(label="打开源文件", command=self._open_source)
        self.menu.add_command(label="打开所在文件夹", command=self._open_source_folder)
        self.menu.add_separator()
        self.menu.add_command(label="从列表中移除", command=self.remove_selected)

        foot = tk.Frame(card.body, bg=CARD)
        foot.pack(fill="x", pady=(S(8), 0))
        self.summary_label = tk.Label(foot, text="尚未添加文件", bg=CARD, fg=MUTED, font=F_SMALL)
        self.summary_label.pack(side="left")
        ttk.Button(foot, text="清空", style="Ghost.TButton",
                   command=self.clear_files).pack(side="right")
        ttk.Button(foot, text="移除选中", style="Ghost.TButton",
                   command=self.remove_selected).pack(side="right", padx=(0, S(6)))

    # --- 输出设置（通栏） ---
    def _build_output_strip(self, parent) -> None:
        box = tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        box.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, S(8)))
        inner = tk.Frame(box, bg=CARD)
        inner.pack(fill="x", padx=S(14), pady=S(7))
        bar = tk.Frame(inner, bg=ACCENT, width=S(3), height=S(13))
        bar.pack(side="left", padx=(0, S(7)))
        bar.pack_propagate(False)
        tk.Label(inner, text="输出设置", bg=CARD, fg=TEXT, font=F_CARD).pack(side="left",
                                                                            padx=(0, S(14)))
        self.out_var = tk.StringVar()
        self.out_entry = FlatEntry(inner, self.out_var)
        self.out_entry.pack(side="left", fill="x", expand=True)
        ttk.Button(inner, text="浏览", style="Ghost.TButton",
                   command=self.choose_out_dir).pack(side="left", padx=(S(6), 0))
        ttk.Button(inner, text="打开", style="Ghost.TButton",
                   command=lambda: open_folder(self.output_folder())).pack(side="left",
                                                                          padx=(S(4), 0))
        self.same_as_source_var = tk.BooleanVar()
        self.overwrite_var = tk.BooleanVar()
        ttk.Checkbutton(inner, text="输出到源文件所在目录", variable=self.same_as_source_var,
                        style="Card.TCheckbutton",
                        command=self._toggle_out_dir).pack(side="left", padx=(S(14), 0))
        ttk.Checkbutton(inner, text="覆盖同名 PDF", variable=self.overwrite_var,
                        style="Card.TCheckbutton").pack(side="left", padx=(S(10), 0))

    # --- 内容保留 ---
    def _build_keep_card(self, parent) -> None:
        card = Card(parent, "输出内容保留选项", "6 项可独立开关")
        card.grid(row=0, column=0, sticky="ew")
        grid = tk.Frame(card.body, bg=CARD)
        grid.pack(fill="x")
        self.keep_vars = {
            "keep_docinfo": tk.BooleanVar(value=True),
            "keep_comments": tk.BooleanVar(value=True),
            "keep_links": tk.BooleanVar(value=True),
            "keep_footnote_links": tk.BooleanVar(value=True),
            "keep_bookmarks": tk.BooleanVar(value=True),
            "heading_bookmarks": tk.BooleanVar(value=True),
        }
        items = [
            ("keep_docinfo", "保留文档信息", "标题/作者"),
            ("keep_comments", "保留批注", "转为便签"),
            ("keep_links", "保留超链接", "外部链接"),
            ("keep_footnote_links", "保留脚注尾注链接", "页内跳转"),
            ("keep_bookmarks", "保留原有书签", "文档自带"),
            ("heading_bookmarks", "按标题生成书签", "标题 1~9"),
        ]
        grid.grid_columnconfigure(0, weight=1)
        grid.grid_columnconfigure(1, weight=1)
        for idx, (key, label, tip) in enumerate(items):
            cell = tk.Frame(grid, bg=CARD)
            cell.grid(row=idx // 2, column=idx % 2, sticky="w")
            ttk.Checkbutton(cell, text=label, variable=self.keep_vars[key],
                            style="Card.TCheckbutton").pack(side="left")
            tk.Label(cell, text=tip, bg=CARD, fg="#aeb4bf", font=F_TINY).pack(side="left",
                                                                              padx=(S(3), 0))
        self.bookmark_hint = tk.Label(grid, text="", bg=CARD, fg="#aeb4bf",
                                      font=F_TINY, anchor="w")
        self.bookmark_hint.grid(row=3, column=0, columnspan=2, sticky="w",
                                pady=(S(4), 0))
        for key in ("keep_bookmarks", "heading_bookmarks"):
            self.keep_vars[key].trace_add("write", lambda *_: self._sync_bookmark_state())

    # --- 安全与权限 ---
    def _build_security_card(self, parent) -> None:
        card = Card(parent, "PDF 安全与权限", "加密与限制")
        card.grid(row=1, column=0, sticky="ew", pady=(S(8), 0))

        pw_row = tk.Frame(card.body, bg=CARD)
        pw_row.pack(fill="x")
        tk.Label(pw_row, text="打开密码", bg=CARD, fg=MUTED, font=F_SMALL,
                 anchor="w").pack(side="left", padx=(0, S(6)))
        self.pw_var = tk.StringVar()
        self.pw_entry = FlatEntry(pw_row, self.pw_var, show="●")
        self.pw_entry.pack(side="left", fill="x", expand=True)
        self.pw_toggle = ttk.Button(pw_row, text="显示", style="Ghost.TButton",
                                    command=self._toggle_password)
        self.pw_toggle.pack(side="left", padx=(S(6), 0))

        pw_row2 = tk.Frame(card.body, bg=CARD)
        pw_row2.pack(fill="x", pady=(S(5), 0))
        tk.Label(pw_row2, text="确认密码", bg=CARD, fg=MUTED, font=F_SMALL,
                 anchor="w").pack(side="left", padx=(0, S(6)))
        self.pw2_var = tk.StringVar()
        self.pw2_entry = FlatEntry(pw_row2, self.pw2_var, show="●")
        self.pw2_entry.pack(side="left", fill="x", expand=True)
        tk.Frame(pw_row2, bg=CARD, width=S(56), height=1).pack(side="left", padx=(S(6), 0))

        tk.Frame(card.body, bg="#edf0f5", height=1).pack(fill="x", pady=(S(7), S(5)))
        tk.Label(card.body, text="内容权限", bg=CARD, fg=TEXT,
                 font=(FONT, 9, "bold")).pack(anchor="w")
        perm = tk.Frame(card.body, bg=CARD)
        perm.pack(fill="x")
        self.perm_vars = {
            "allow_modify": tk.BooleanVar(value=True),
            "allow_copy": tk.BooleanVar(value=True),
            "allow_annotate": tk.BooleanVar(value=True),
        }
        for key, label in (("allow_modify", "允许修改文档"),
                           ("allow_copy", "允许复制内容"),
                           ("allow_annotate", "允许添加批注")):
            ttk.Checkbutton(perm, text=label, variable=self.perm_vars[key],
                            style="Card.TCheckbutton").pack(side="left", padx=(0, S(8)))

        tk.Label(card.body, text="打印权限（三选一）", bg=CARD, fg=TEXT,
                 font=(FONT, 9, "bold")).pack(anchor="w", pady=(S(4), 0))
        self.print_var = tk.StringVar(value=config.PRINT_FULL)
        pr = tk.Frame(card.body, bg=CARD)
        pr.pack(fill="x")
        for key, label in ((config.PRINT_FULL, "不受限制打印"),
                           (config.PRINT_LOW, "低质量打印"),
                           (config.PRINT_NONE, "不允许打印")):
            ttk.Radiobutton(pr, text=label, value=key, variable=self.print_var,
                            style="Card.TRadiobutton").pack(side="left", padx=(0, S(8)))
        tk.Label(card.body, text="权限由 PDF 阅读器执行，建议同时设置打开密码。",
                 bg=CARD, fg="#aeb4bf", font=F_TINY, wraplength=S(370),
                 justify="left").pack(anchor="w", pady=(S(4), 0))

    # --- 底部操作栏 ---
    def _build_footer(self) -> None:
        ftr = tk.Frame(self, bg=CARD)
        ftr.pack(side="bottom", fill="x")
        tk.Frame(self, bg=BORDER, height=1).pack(side="bottom", fill="x")
        inner = tk.Frame(ftr, bg=CARD)
        inner.pack(fill="x", padx=S(18), pady=S(7))

        top = tk.Frame(inner, bg=CARD)
        top.pack(fill="x")
        self.status_label = tk.Label(top, text="就绪 · 请添加待转换文件", bg=CARD, fg=TEXT,
                                     font=F_SMALL, anchor="w")
        self.status_label.pack(side="left")
        self.counter_label = tk.Label(top, text="", bg=CARD, fg=MUTED, font=F_SMALL)
        self.counter_label.pack(side="right")

        self.progress = ttk.Progressbar(inner, style="Accent.Horizontal.TProgressbar",
                                        mode="determinate", maximum=100)
        self.progress.pack(fill="x", pady=(S(5), S(7)))

        btns = tk.Frame(inner, bg=CARD)
        btns.pack(fill="x")
        ttk.Button(btns, text="打开输出目录", style="Ghost.TButton",
                   command=lambda: open_folder(self.output_folder())).pack(side="left")
        self.retry_btn = ttk.Button(btns, text="重试失败文件", style="Ghost.TButton",
                                    command=self.retry_failed)
        self.start_btn = ttk.Button(btns, text="开始转换", style="Primary.TButton",
                                    command=self.start_convert)
        self.start_btn.pack(side="right")
        self.stop_btn = ttk.Button(btns, text="停止", style="Ghost.TButton",
                                   command=self.stop_convert)

    # ---------------- 设置读写 ----------------
    def _load_settings_into_ui(self) -> None:
        st = self.settings
        self.out_var.set(st.out_dir or os.path.join(os.path.expanduser("~"), "Desktop"))
        self.same_as_source_var.set(st.same_as_source)
        self.overwrite_var.set(st.overwrite)
        self.recursive_var.set(st.recursive)
        for key, var in self.keep_vars.items():
            var.set(bool(getattr(st, key)))
        for key, var in self.perm_vars.items():
            var.set(bool(getattr(st, key)))
        self.print_var.set(st.print_mode)
        mapping = {"auto": "自动（优先 WPS）", "wps": "WPS Office", "office": "Microsoft Office"}
        self.engine_var.set(mapping.get(st.engine, "自动（优先 WPS）"))
        self._toggle_out_dir()

    def _collect_settings(self) -> config.Settings:
        st = self.settings
        st.out_dir = self.out_var.get().strip()
        st.same_as_source = self.same_as_source_var.get()
        st.overwrite = self.overwrite_var.get()
        st.recursive = self.recursive_var.get()
        st.engine = {"自动（优先 WPS）": "auto", "WPS Office": "wps",
                     "Microsoft Office": "office"}.get(self.engine_var.get(), "auto")
        for key, var in self.keep_vars.items():
            setattr(st, key, bool(var.get()))
        for key, var in self.perm_vars.items():
            setattr(st, key, bool(var.get()))
        st.print_mode = self.print_var.get()
        st.password = self.pw_var.get()
        return st

    def _toggle_out_dir(self) -> None:
        disabled = self.same_as_source_var.get()
        self.out_entry.entry.configure(state="disabled" if disabled else "normal",
                                       disabledbackground="#f2f4f7",
                                       disabledforeground=MUTED)

    def _sync_bookmark_state(self) -> None:
        # 两个选项互相独立：一个管源文档里的书签，一个按标题重建大纲
        bookmarks_on = bool(self.keep_vars["heading_bookmarks"].get()
                            or self.keep_vars["keep_bookmarks"].get())
        if hasattr(self, "bookmark_hint"):
            self.bookmark_hint.configure(
                text="" if bookmarks_on else "未开启任何书签选项，输出 PDF 不含书签。")

    def _toggle_password(self) -> None:
        self._pw_visible = not self._pw_visible
        char = "" if self._pw_visible else "●"
        self.pw_entry.entry.configure(show=char)
        self.pw2_entry.entry.configure(show=char)
        self.pw_toggle.configure(text="隐藏" if self._pw_visible else "显示")

    def _update_engine_hint(self) -> None:
        text = formats.engine_summary()
        ok = "已就绪" in text
        self.engine_chip.configure(text=text, fg=OK if ok else ERR,
                                   bg="#eefaf1" if ok else "#fdeceb")

    # ---------------- 文件列表 ----------------
    def add_files(self) -> None:
        if self.busy:
            return
        initial = self.settings.last_input_dir or os.path.expanduser("~")
        picked = filedialog.askopenfilenames(title="选择要转换的 WPS / Office 文档",
                                             initialdir=initial,
                                             filetypes=formats.FILE_DIALOG_TYPES)
        if not picked:
            return
        self.settings.last_input_dir = os.path.dirname(picked[0])
        added, skipped, unsupported = 0, 0, []
        for path in picked:
            item = scanner.make_input(path)
            if item is None:
                unsupported.append(os.path.basename(path))
                continue
            key = os.path.normcase(item.path)
            if key in self.files:
                skipped += 1
                continue
            self._append(item)
            added += 1
        self._after_add(added, skipped, unsupported)

    def add_folder(self) -> None:
        if self.busy:
            return
        initial = self.settings.last_input_dir or os.path.expanduser("~")
        folder = filedialog.askdirectory(title="选择包含文档的文件夹", initialdir=initial)
        if not folder:
            return
        self.settings.last_input_dir = folder
        self.status_label.configure(text="正在扫描文件夹…")
        self.update_idletasks()
        existing = set(self.files)
        found = scanner.scan_folder(folder, self.recursive_var.get(), skip=existing)
        for item in found:
            self._append(item)
        self._rebuild_tree()
        self._refresh_summary()
        msg = f"已从文件夹导入 {len(found)} 个文件" if found else "该文件夹中没有可转换的文档"
        self.status_label.configure(text=msg)

    def _append(self, item: scanner.InputFile) -> None:
        key = os.path.normcase(item.path)
        self.files[key] = item
        self.order.append(key)

    def _after_add(self, added: int, skipped: int, unsupported: list[str]) -> None:
        self._rebuild_tree()
        self._refresh_summary()
        parts = []
        if added:
            parts.append(f"已添加 {added} 个文件")
        if skipped:
            parts.append(f"跳过重复 {skipped} 个")
        if unsupported:
            parts.append(f"忽略不支持的文件 {len(unsupported)} 个")
        if parts:
            self.status_label.configure(text=" · ".join(parts))

    def _rebuild_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for idx, key in enumerate(self.order, start=1):
            self._insert_row(idx, key)

    def _row_tags(self, idx: int, item: scanner.InputFile) -> tuple:
        tags = ("odd" if idx % 2 else "even",)
        if item.status != "pending":
            tags = tags + (f"st_{item.status}",)
        return tags

    def _insert_row(self, idx: int, key: str) -> None:
        item = self.files[key]
        self.tree.insert("", "end", iid=key, values=self._row_values(idx, item),
                         tags=self._row_tags(idx, item))

    @staticmethod
    def _row_values(idx: int, item: scanner.InputFile) -> tuple:
        return (idx, item.name, item.label, formats.human_size(item.size),
                STATUS_TEXT.get(item.status, item.status))

    def _refresh_row(self, key: str) -> None:
        if not self.tree.exists(key):
            return
        item = self.files[key]
        try:
            idx = self.order.index(key) + 1
        except ValueError:
            idx = self.tree.index(key) + 1
        self.tree.item(key, values=self._row_values(idx, item), tags=self._row_tags(idx, item))

    def _selection_keys(self) -> list[str]:
        return list(self.tree.selection())

    def remove_selected(self) -> None:
        if self.busy:
            return
        keys = self._selection_keys()
        if not keys:
            return
        for key in keys:
            self.files.pop(key, None)
            if key in self.order:
                self.order.remove(key)
        self._rebuild_tree()
        self._refresh_summary()
        self.status_label.configure(text=f"已移除 {len(keys)} 个文件")

    def clear_files(self) -> None:
        if self.busy:
            return
        self.files.clear()
        self.order.clear()
        self._rebuild_tree()
        self._refresh_summary()
        self.progress["value"] = 0
        self.counter_label.configure(text="")
        self.status_label.configure(text="就绪 · 请添加待转换文件")

    def _refresh_summary(self) -> None:
        total = len(self.order)
        if total == 0:
            self.summary_label.configure(text="尚未添加文件")
            return
        size = sum(self.files[k].size for k in self.order)
        done = sum(1 for k in self.order if self.files[k].status == "done")
        failed = sum(1 for k in self.order if self.files[k].status == "failed")
        text = f"共 {total} 个文件 · 合计 {formats.human_size(size)}"
        if done or failed:
            text += f" · 已完成 {done} · 失败 {failed}"
        self.summary_label.configure(text=text)

    # ---------------- 交互细节 ----------------
    def _current_item(self) -> scanner.InputFile | None:
        keys = self._selection_keys()
        if not keys:
            return None
        return self.files.get(keys[0])

    def _show_detail(self, event=None) -> None:
        if event is not None and self.tree.identify_row(event.y) == "":
            return
        item = self._current_item()
        if item is not None:
            DetailDialog(self, item)

    def _open_source(self) -> None:
        item = self._current_item()
        if item and os.path.exists(item.path):
            try:
                os.startfile(item.path)  # noqa: S606
            except Exception as exc:  # noqa: BLE001
                messagebox.showerror("无法打开", str(exc))

    def _open_source_folder(self) -> None:
        item = self._current_item()
        if item:
            open_folder(item.folder)

    def _popup_menu(self, event) -> None:
        row = self.tree.identify_row(event.y)
        if not row:
            return
        if row not in self.tree.selection():
            self.tree.selection_set(row)
        self.menu.tk_popup(event.x_root, event.y_root)

    # ---------------- 目录 ----------------
    def output_folder(self) -> str:
        if self.same_as_source_var.get():
            item = self._current_item()
            if item:
                return item.folder
            if self.order:
                return self.files[self.order[0]].folder
        path = self.out_var.get().strip()
        return os.path.expandvars(os.path.expanduser(path)) if path else ""

    def choose_out_dir(self) -> None:
        initial = self.output_folder() or os.path.expanduser("~")
        folder = filedialog.askdirectory(title="选择 PDF 输出目录", initialdir=initial)
        if folder:
            self.out_var.set(os.path.normpath(folder))
            self.same_as_source_var.set(False)
            self._toggle_out_dir()

    # ---------------- 转换流程 ----------------
    def _validate(self) -> tuple[bool, str]:
        if not self.order:
            return False, "请先添加需要转换的文件。"
        if not self.same_as_source_var.get():
            out_dir = self.out_var.get().strip()
            if not out_dir:
                return False, "请选择 PDF 输出目录。"
            out_dir = os.path.expandvars(os.path.expanduser(out_dir))
            try:
                os.makedirs(out_dir, exist_ok=True)
            except OSError as exc:
                return False, f"输出目录不可用：{exc}"
            if not os.access(out_dir, os.W_OK):
                return False, "输出目录没有写入权限，请更换目录。"
        pw, pw2 = self.pw_var.get(), self.pw2_var.get()
        if pw != pw2:
            return False, "两次输入的打开密码不一致。"
        if pw and len(pw) < 4:
            return False, "打开密码建议不少于 4 位。"
        return True, ""

    def _collect_jobs(self, keys: list[str]) -> list[dict]:
        st = self._collect_settings()
        opts = st.job_options()
        out_dir = os.path.expandvars(os.path.expanduser(st.out_dir or ""))
        jobs = []
        self.used_targets = set()
        for key in keys:
            item = self.files[key]
            dst = runner.resolve_target(item.path, out_dir, st.same_as_source,
                                        st.overwrite, self.used_targets)
            item.output = dst
            jobs.append({"index": key, "src": item.path, "dst": dst, "opts": opts,
                         "size": item.size})
        return jobs

    def start_convert(self) -> None:
        if self.busy:
            return
        ok, msg = self._validate()
        if not ok:
            messagebox.showwarning("无法开始", msg)
            return
        keys = [k for k in self.order
                if self.files[k].status in ("pending", "failed", "cancelled")]
        reset_all = False
        if not keys:
            if not messagebox.askyesno("重新转换", "列表中的文件都已转换完成，是否全部重新转换？"):
                return
            keys = list(self.order)
            reset_all = True
        probe = formats.probe_engines()
        wps_needed = [k for k in keys if self.files[k].wps_only]
        if wps_needed and not probe["wps_installed"]:
            if not messagebox.askyesno(
                    "缺少 WPS Office",
                    f"{len(wps_needed)} 个文件是 WPS 专有格式（.wps/.et/.dps），"
                    "当前系统未检测到 WPS Office，这些文件将无法转换。\n\n是否继续转换其余文件？"):
                return
        self._run(keys, reset_all=reset_all)

    def retry_failed(self) -> None:
        if self.busy:
            return
        keys = [k for k in self.order if self.files[k].status == "failed"]
        if not keys:
            messagebox.showinfo("提示", "当前没有失败的文件。")
            return
        self._run(keys)

    def retry_single(self, item: scanner.InputFile) -> None:
        if self.busy:
            messagebox.showinfo("提示", "正在转换中，请稍后再试。")
            return
        self._run([os.path.normcase(item.path)])

    def _run(self, keys: list[str], reset_all: bool = False) -> None:
        if reset_all:
            for k in self.order:
                self._reset_item(self.files[k])
        for k in keys:
            self._reset_item(self.files[k])
        jobs = self._collect_jobs(keys)
        self._rebuild_tree()
        self._set_busy(True)
        self.progress.configure(maximum=len(jobs), value=0)
        self.counter_label.configure(text=f"0 / {len(jobs)}")
        self.status_label.configure(text="正在启动转换引擎…")
        self.batch = runner.BatchRunner(jobs, self.events)
        self.batch.start()

    @staticmethod
    def _reset_item(item: scanner.InputFile) -> None:
        item.status = "pending"
        item.error = ""
        item.detail = ""
        item.output = ""
        item.pages = 0

    def stop_convert(self) -> None:
        if self.batch and self.batch.is_alive():
            self.batch.stop()
            self.status_label.configure(text="正在停止：等待当前文件完成后结束…")
            self.stop_btn.configure(state="disabled")

    def _set_busy(self, busy: bool) -> None:
        self.busy = busy
        if busy:
            self.start_btn.pack_forget()
            self.retry_btn.pack_forget()
            self.stop_btn.pack(side="right")
            self.stop_btn.configure(state="normal")
        else:
            self.stop_btn.pack_forget()
            self.start_btn.pack(side="right")
            self._refresh_retry_btn()

    def _refresh_retry_btn(self) -> None:
        failed = [k for k in self.order if self.files[k].status == "failed"]
        if failed:
            self.retry_btn.configure(text=f"重试失败文件 ({len(failed)})")
            if not self.retry_btn.winfo_ismapped():
                self.retry_btn.pack(side="left", padx=(S(8), 0))
        else:
            self.retry_btn.pack_forget()

    # ---------------- 事件循环 ----------------
    def _poll_events(self) -> None:
        try:
            while True:
                self._handle_event(self.events.get_nowait())
        except queue.Empty:
            pass
        except Exception:  # noqa: BLE001
            traceback.print_exc()
        self.after(120, self._poll_events)

    def _handle_event(self, ev: dict) -> None:
        kind = ev.get("type")
        if kind == "begin":
            self.status_label.configure(text=f"开始转换，共 {ev['total']} 个文件…")
        elif kind == "start":
            item = self.files.get(ev["index"])
            if item:
                item.status = "running"
                self._refresh_row(ev["index"])
                self.tree.see(ev["index"])
            self.status_label.configure(
                text=f"正在转换（{ev['done'] + 1}/{ev['total']}）：{shorten(ev['name'], 40)}")
        elif kind in ("done", "fail"):
            key = ev["index"]
            item = self.files.get(key)
            if item:
                if kind == "done":
                    res = ev.get("result") or {}
                    item.status = "done"
                    item.pages = res.get("pages") or 0
                    item.bookmarks = res.get("bookmarks") or 0
                    item.comments = res.get("comments_added") or 0
                    item.error = ""
                    bits = []
                    if res.get("engine"):
                        bits.append(f"引擎：{res['engine']}")
                    item.detail = " · ".join(bits)
                else:
                    item.status = "failed"
                    item.error = ev.get("error") or "未知错误"
                    item.detail = ev.get("detail") or ""
                self._refresh_row(key)
            self.progress["value"] = ev["done"]
            self.counter_label.configure(text=f"{ev['done']} / {ev['total']}")
            self._refresh_summary()
        elif kind == "log":
            self.status_label.configure(text=shorten(ev.get("text", ""), 70))
        elif kind == "finish":
            self._on_finished(ev)

    def _on_finished(self, ev: dict) -> None:
        self.batch = None
        self._set_busy(False)
        self._refresh_summary()
        self.progress["value"] = ev["total"]
        self.counter_label.configure(text=f"{ev['done']} / {ev['total']}")
        failed = ev["failed"]
        text = f"已完成：成功 {ev['ok']} 个"
        if failed:
            text += f"，失败 {failed} 个"
        text += f"，用时 {ev['seconds']} 秒"
        self.status_label.configure(text=text)
        self._refresh_retry_btn()
        if ev.get("done", 0) == 0 and ev.get("cancelled"):
            return
        ResultDialog(self, ev["ok"], failed, ev["seconds"], self.output_folder(),
                     bool(ev.get("cancelled")))

    # ---------------- 关闭 ----------------
    def _on_close(self) -> None:
        try:
            if self.batch and self.batch.is_alive():
                if not messagebox.askyesno("正在转换", "转换尚未完成，确定要退出吗？"):
                    return
                self.batch.stop()
                self.batch.join(timeout=3)
            config.save_settings(self._collect_settings())
        finally:
            self.destroy()


def run() -> None:
    App().mainloop()
