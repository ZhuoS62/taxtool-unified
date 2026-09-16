#!/usr/bin/env python3
"""袋鼠报税 - 简易图形界面 (tkinter)"""
import importlib
import os
import subprocess
import sys
import threading
import tkinter as tk
from dataclasses import dataclass
from tkinter import ttk, messagebox
from pathlib import Path
from collections import Counter

IMAGE_EXTS = frozenset({".jpg", ".jpeg", ".png"})


def get_user_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def scan_image_folders(user_dir: Path) -> list[tuple[str, int]]:
    folders = []
    for path in sorted(user_dir.iterdir()):
        if not path.is_dir() or path.name.startswith("."):
            continue
        count = sum(
            1 for child in path.iterdir()
            if child.is_file() and child.suffix.lower() in IMAGE_EXTS
        )
        if count:
            folders.append((path.name, count))
    return folders


class RuntimeLoadError(RuntimeError):
    pass


def load_tax_runtime(importer=None):
    if importer is None:
        importer = importlib.import_module
    runtime = importer("report_tax")
    try:
        runtime.check_tesseract()
    except SystemExit as exc:
        raise RuntimeLoadError(
            "没有可用的识别后端：本机没有 tesseract（打包版故意不含），"
            "而且程序同级目录找不到 tencent_ocr.txt。\n\n"
            "解决办法：把 tencent_ocr.txt（两行：SecretId、SecretKey）"
            "放到 EXE 同一个文件夹后重新打开。") from exc
    return runtime


def open_output_file(path: Path, platform: str = sys.platform) -> None:
    path = path.resolve()
    if platform == "win32":
        os.startfile(path)  # type: ignore[attr-defined]
    elif platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


@dataclass
class WorkflowState:
    step: str = "select"
    runtime_status: str = "checking"
    runtime_error: str | None = None
    selected_folder: str | None = None
    output_path: Path | None = None
    count: int = 0
    date: str = ""
    total: int = 0

    @property
    def can_start(self) -> bool:
        return (
            self.runtime_status == "ready"
            and self.selected_folder is not None
            and self.step == "select"
        )

    @property
    def can_retry(self) -> bool:
        return self.runtime_status == "error"

    def mark_runtime_ready(self) -> None:
        self.runtime_status = "ready"
        self.runtime_error = None

    def mark_runtime_error(self, message: str) -> None:
        self.runtime_status = "error"
        self.runtime_error = message

    def select_folder(self, name: str) -> None:
        self.selected_folder = name

    def start_processing(self) -> None:
        if not self.can_start:
            raise RuntimeError("OCR 未就绪或未选择文件夹")
        self.step = "processing"

    def complete(self, output_path: Path, count: int, date: str, total: int) -> None:
        self.step = "complete"
        self.output_path = output_path
        self.count = count
        self.date = date
        self.total = total

    def reset(self) -> None:
        self.step = "select"
        self.selected_folder = None
        self.output_path = None
        self.count = 0
        self.date = ""
        self.total = 0


def pick_dominant_date_raw(rows: list[dict]) -> str:
    """不打印、不交互的版本，平票时返回第一"""
    counter = Counter(r["date"] for r in rows)
    top = counter.most_common()
    return top[0][0]


class TaxApp:
    # 视觉契约：只调整呈现层，不改变报税流程和识别逻辑。
    APP_VERSION = "1.4.8"
    WINDOW_SIZE = "860x640"
    MIN_WINDOW_SIZE = (760, 560)
    SIDEBAR_WIDTH = 208
    APP_BG = "#F3F6FA"
    SURFACE = "#FFFFFF"
    SOFT_BG = "#F7F9FC"
    NAV = "#102A43"
    NAV_ACTIVE = "#183B56"
    NAV_MUTED = "#9FB3C8"
    BLUE = "#2563EB"
    BLUE_HOVER = "#1D4ED8"
    GREEN = "#21875A"
    GREEN_BG = "#E8F6EF"
    RED = "#C83C3C"
    RED_BG = "#FFF0F0"
    WARNING = "#8A6116"
    WARNING_BG = "#FFF4D6"
    TEXT = "#182230"
    MUTED = "#667085"
    BORDER = "#DFE4EA"
    LOG_BG = "#17212B"
    STEP_LINE = "#2A4964"
    EMPTY_STATE_TITLE = "还没有可处理的账单"
    EMPTY_STATE_HINT = "把账单截图放入程序同级目录中的文件夹"
    SELECTION_HINT = "请选择一个文件夹"
    BATCH_COUNT_SUFFIX = "个批次"
    BG = APP_BG

    def __init__(
        self,
        root: tk.Tk,
        runtime=None,
        user_dir: Path | None = None,
        auto_initialize: bool = True,
        runtime_loader=load_tax_runtime,
    ):
        self.root = root
        self.runtime = runtime
        self.runtime_loader = runtime_loader
        self.user_dir = user_dir or get_user_dir()
        self.state = WorkflowState()
        self.log_visible = False
        self._cancel = False
        self._runtime_checking = False
        self.detail_buttons = []

        if runtime is not None:
            self.state.mark_runtime_ready()

        self.root.title(f"袋鼠报税-小卓版 v{self.APP_VERSION}")
        self.root.geometry(self.WINDOW_SIZE)
        self.root.minsize(*self.MIN_WINDOW_SIZE)
        self.root.configure(bg=self.APP_BG)
        self._configure_styles()
        self._build_shell()
        self._build_steps()
        self._build_log_panel()
        self._refresh()
        self._render_state()

        self.auto_initialize = auto_initialize
        if auto_initialize and runtime is None:
            self.root.after(50, self._begin_runtime_check)

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure(".", font=("", 10))
        style.configure(
            "Treeview",
            background=self.SURFACE,
            fieldbackground=self.SURFACE,
            foreground=self.TEXT,
            rowheight=42,
            borderwidth=0,
            relief="flat",
        )
        style.configure(
            "Treeview.Heading",
            background=self.SOFT_BG,
            foreground=self.MUTED,
            font=("", 9, "bold"),
            padding=(10, 9),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", "#E8F1FF")], foreground=[("selected", self.TEXT)])
        style.configure(
            "Primary.TButton",
            background=self.BLUE,
            foreground="white",
            padding=(16, 10),
            borderwidth=0,
            font=("", 10, "bold"),
        )
        style.map(
            "Primary.TButton",
            background=[("active", self.BLUE_HOVER), ("pressed", self.BLUE_HOVER), ("disabled", "#AAB8CC")],
            foreground=[("disabled", "#F8FAFC")],
        )
        style.configure(
            "Secondary.TButton",
            background=self.SURFACE,
            foreground="#344054",
            padding=(13, 9),
            borderwidth=1,
            relief="flat",
        )
        style.map("Secondary.TButton", background=[("active", "#F1F5F9"), ("pressed", "#E7EEF7")])
        style.configure(
            "Danger.TButton",
            background=self.SURFACE,
            foreground=self.RED,
            padding=(13, 9),
            borderwidth=1,
            relief="flat",
        )
        style.map("Danger.TButton", background=[("active", self.RED_BG), ("pressed", "#FFE4E4")])
        style.configure(
            "Tax.TEntry",
            padding=(9, 7),
            fieldbackground=self.SURFACE,
            foreground=self.TEXT,
        )
        style.configure(
            "Blue.Horizontal.TProgressbar",
            troughcolor="#E5ECF4",
            background=self.BLUE,
            borderwidth=0,
            thickness=10,
        )

    def _build_shell(self) -> None:
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(1, weight=1)

        self.nav = tk.Frame(self.root, bg=self.NAV, width=self.SIDEBAR_WIDTH)
        self.nav.grid(row=0, column=0, sticky="nsew")
        self.nav.grid_propagate(False)

        brand = tk.Frame(self.nav, bg=self.NAV)
        brand.pack(fill="x", padx=18, pady=(24, 30))
        mark = tk.Frame(brand, bg=self.BLUE, width=34, height=34)
        mark.pack(side="left")
        mark.pack_propagate(False)
        tk.Label(mark, text="袋", bg=self.BLUE, fg="white", font=("", 15, "bold")).pack(expand=True)
        brand_text = tk.Frame(brand, bg=self.NAV)
        brand_text.pack(side="left", padx=(10, 0))
        tk.Label(brand_text, text="袋鼠报税", bg=self.NAV, fg="white", font=("", 14, "bold")).pack(anchor="w")
        tk.Label(brand_text, text="账单截图 → Excel", bg=self.NAV, fg=self.NAV_MUTED, font=("", 8)).pack(anchor="w", pady=(3, 0))
        tk.Label(self.nav, text="处理流程", bg=self.NAV, fg=self.NAV_MUTED, font=("", 8, "bold")).pack(
            anchor="w", padx=22, pady=(0, 8)
        )

        self.step_labels = {}
        self.step_rows = {}
        for key, number, text in (
            ("select", "1", "选择账单"),
            ("processing", "2", "识别交易"),
            ("complete", "3", "生成 Excel"),
        ):
            row = tk.Frame(self.nav, bg=self.NAV, padx=8, pady=7)
            row.pack(fill="x", padx=14, pady=3)
            badge = tk.Label(row, text=number, width=2, bg=self.NAV, fg=self.NAV_MUTED, font=("", 9, "bold"), padx=2, pady=3)
            badge.pack(side="left")
            label = tk.Label(row, text=text, bg=self.NAV, fg=self.NAV_MUTED, font=("", 10), anchor="w")
            label.pack(side="left", padx=(10, 0))
            self.step_labels[key] = (badge, label, number)
            self.step_rows[key] = row
            if key != "complete":
                tk.Frame(self.nav, bg=self.STEP_LINE, width=1, height=8).pack(anchor="w", padx=31)

        footer = tk.Frame(self.nav, bg=self.NAV)
        footer.pack(side="bottom", fill="x", padx=22, pady=20)
        tk.Frame(footer, bg="#2A4964", height=1).pack(fill="x", pady=(0, 11))
        tk.Label(footer, text=f"v{self.APP_VERSION}", bg=self.NAV, fg="#6F8AA5", font=("", 8)).pack(anchor="center")

        self.content = tk.Frame(self.root, bg=self.APP_BG)
        self.content.grid(row=0, column=1, sticky="nsew")
        self.content.grid_rowconfigure(0, weight=1)
        self.content.grid_rowconfigure(1, weight=0)
        self.content.grid_columnconfigure(0, weight=1)

    def _build_steps(self) -> None:
        self.step_frames = {
            "select": tk.Frame(self.content, bg=self.APP_BG),
            "processing": tk.Frame(self.content, bg=self.APP_BG),
            "complete": tk.Frame(self.content, bg=self.APP_BG),
        }
        for frame in self.step_frames.values():
            frame.grid(row=0, column=0, sticky="nsew")

        self._build_select_step(self.step_frames["select"])
        self._build_processing_step(self.step_frames["processing"])
        self._build_complete_step(self.step_frames["complete"])

    def _page_header(self, parent: tk.Widget, title: str, subtitle: str, step_text: str = "工作区") -> tk.Frame:
        header = tk.Frame(parent, bg=self.APP_BG)
        header.pack(fill="x", padx=36, pady=(28, 18))
        text = tk.Frame(header, bg=self.APP_BG)
        text.pack(side="left", fill="x", expand=True)
        tk.Label(text, text=step_text, bg=self.APP_BG, fg=self.BLUE, font=("", 8, "bold")).pack(anchor="w")
        tk.Label(text, text=title, bg=self.APP_BG, fg=self.TEXT, font=("", 20, "bold")).pack(anchor="w", pady=(4, 0))
        tk.Label(text, text=subtitle, bg=self.APP_BG, fg=self.MUTED, font=("", 10)).pack(anchor="w", pady=(5, 0))
        return header

    def _build_select_step(self, frame: tk.Frame) -> None:
        header = self._page_header(frame, "选择账单文件夹", "选择本次需要处理的交易截图", "第 1 步 / 3")
        self.runtime_badge = tk.Label(
            header,
            text="正在检查 OCR",
            bg=self.WARNING_BG,
            fg=self.WARNING,
            padx=12,
            pady=6,
            font=("", 9, "bold"),
            highlightbackground="#F0D89A",
            highlightthickness=1,
        )
        self.runtime_badge.pack(side="right")

        self.runtime_error_frame = tk.Frame(frame, bg=self.RED_BG, highlightbackground="#F0CACA", highlightthickness=1)
        self.runtime_error_label = tk.Label(
            self.runtime_error_frame,
            text="",
            bg=self.RED_BG,
            fg=self.RED,
            anchor="w",
            justify="left",
            wraplength=500,
            font=("", 9),
        )
        self.runtime_error_label.pack(side="left", fill="x", expand=True, padx=12, pady=10)
        self.retry_btn = ttk.Button(
            self.runtime_error_frame,
            text="重新检查",
            style="Secondary.TButton",
            command=self._begin_runtime_check,
        )
        self.retry_btn.pack(side="right", padx=10, pady=7)

        table = tk.Frame(frame, bg=self.SURFACE, highlightbackground=self.BORDER, highlightthickness=1)
        table.pack(fill="both", expand=True, padx=36, pady=(0, 14))
        table_header = tk.Frame(table, bg=self.SURFACE)
        table_header.pack(fill="x", padx=18, pady=(14, 10))
        table_title = tk.Frame(table_header, bg=self.SURFACE)
        table_title.pack(side="left", fill="x", expand=True)
        tk.Label(
            table_title, text="账单文件夹", bg=self.SURFACE, fg=self.TEXT,
            font=("", 11, "bold"),
        ).pack(anchor="w")
        tk.Label(
            table_title, text="每个文件夹会作为一批处理", bg=self.SURFACE, fg=self.MUTED,
            font=("", 9),
        ).pack(anchor="w", pady=(3, 0))
        self.batch_count_badge = tk.Label(
            table_header, text=f"0 {self.BATCH_COUNT_SUFFIX}",
            bg="#EEF4FF", fg=self.BLUE, padx=10, pady=5,
            font=("", 8, "bold"),
            highlightbackground="#D5E3FF", highlightthickness=1,
        )
        self.batch_count_badge.pack(side="right", anchor="s")
        tk.Frame(table, bg=self.BORDER, height=1).pack(fill="x")

        table_body = tk.Frame(table, bg=self.SURFACE)
        table_body.pack(fill="both", expand=True)
        table_body.grid_rowconfigure(0, weight=1)
        table_body.grid_columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(
            table_body,
            columns=("name", "count"),
            show="headings",
            selectmode="browse",
            height=8,
            style="Treeview",
        )
        self.tree.heading("name", text="文件夹")
        self.tree.heading("count", text="图片数量")
        self.tree.column("name", minwidth=220, stretch=True)
        self.tree.column("count", width=110, anchor="center", stretch=False)
        self.tree.tag_configure("even", background=self.SURFACE)
        self.tree.tag_configure("odd", background="#FBFCFE")
        self.tree.grid(row=0, column=0, sticky="nsew", padx=(1, 0), pady=1)
        self.table_scrollbar = ttk.Scrollbar(table_body, orient="vertical", command=self.tree.yview)
        self.table_scrollbar.grid(row=0, column=1, sticky="ns", pady=1)
        self.tree.configure(yscrollcommand=self.table_scrollbar.set)
        self.tree.bind("<<TreeviewSelect>>", self._on_folder_selected)
        self.tree.bind("<Double-1>", lambda _event: self._start())

        self.empty_state = tk.Frame(table_body, bg=self.SURFACE)
        empty_mark = tk.Frame(
            self.empty_state, bg="#EEF4FF", width=52, height=52,
            highlightbackground="#D5E3FF", highlightthickness=1,
        )
        empty_mark.pack()
        empty_mark.pack_propagate(False)
        tk.Label(empty_mark, text="＋", bg="#EEF4FF", fg=self.BLUE, font=("", 21, "bold")).pack(expand=True)
        tk.Label(
            self.empty_state, text=self.EMPTY_STATE_TITLE, bg=self.SURFACE,
            fg=self.TEXT, font=("", 11, "bold"),
        ).pack(pady=(12, 4))
        tk.Label(
            self.empty_state, text=self.EMPTY_STATE_HINT, bg=self.SURFACE,
            fg=self.MUTED, font=("", 9),
        ).pack()
        tk.Label(
            self.empty_state, text="支持 JPG、JPEG、PNG 格式", bg=self.SURFACE,
            fg=self.MUTED, font=("", 8),
        ).pack(pady=(4, 10))
        ttk.Button(
            self.empty_state, text="刷新列表", style="Secondary.TButton",
            command=self._refresh,
        ).pack()

        footer = tk.Frame(frame, bg=self.APP_BG)
        footer.pack(fill="x", padx=36, pady=(0, 22))
        status_group = tk.Frame(footer, bg=self.APP_BG)
        status_group.pack(side="left")
        self.folder_status = tk.Label(status_group, text="", bg=self.APP_BG, fg=self.MUTED, font=("", 9))
        self.folder_status.pack(anchor="w")
        self.selection_status = tk.Label(
            status_group, text=self.SELECTION_HINT, bg=self.APP_BG,
            fg=self.MUTED, font=("", 8),
        )
        self.selection_status.pack(anchor="w", pady=(3, 0))
        self.start_btn = ttk.Button(footer, text="开始识别", style="Primary.TButton", command=self._start)
        self.start_btn.pack(side="right")
        # 打包版不含本机 OCR,tencent_ocr.txt 就是唯一开关,
        # 所以即使启动检查失败了,这个按钮也必须看得见、点得动。
        self.config_btn = ttk.Button(footer, text="配置密钥", style="Secondary.TButton",
                                     command=self._open_config_dialog)
        self.config_btn.pack(side="right", padx=(0, 8))
        ttk.Button(footer, text="刷新列表", style="Secondary.TButton", command=self._refresh).pack(side="right", padx=(0, 8))

    def _build_processing_step(self, frame: tk.Frame) -> None:
        self._page_header(frame, "正在识别交易", "请保持软件运行，处理过程中可以取消", "第 2 步 / 3")
        center = tk.Frame(frame, bg=self.SURFACE, highlightbackground=self.BORDER, highlightthickness=1)
        center.pack(fill="x", padx=36, pady=(0, 14))
        self.process_title = tk.Label(center, text="准备处理...", bg=self.SURFACE, fg=self.TEXT, font=("", 15, "bold"))
        self.process_title.pack()
        self.current_file = tk.Label(center, text="", bg=self.SURFACE, fg=self.MUTED, font=("", 9))
        self.current_file.pack(pady=(7, 20))

        progress_box = tk.Frame(frame, bg=self.SOFT_BG, highlightbackground=self.BORDER, highlightthickness=1)
        progress_box.pack(fill="x", padx=36, pady=(0, 14))
        progress_head = tk.Frame(progress_box, bg=self.SOFT_BG)
        progress_head.pack(fill="x", padx=14, pady=(12, 7))
        tk.Label(progress_head, text="识别进度", bg=self.SOFT_BG, fg=self.TEXT, font=("", 9, "bold")).pack(side="left")
        self.progress_percent = tk.Label(progress_head, text="0%", bg=self.SOFT_BG, fg=self.BLUE, font=("", 9, "bold"))
        self.progress_percent.pack(side="right", padx=(10, 0))
        self.progress_count = tk.Label(progress_head, text="0 / 0", bg=self.SOFT_BG, fg=self.MUTED, font=("", 9))
        self.progress_count.pack(side="right")
        self.progress = ttk.Progressbar(progress_box, style="Blue.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", padx=14, pady=(0, 14))

        actions = tk.Frame(frame, bg=self.APP_BG)
        actions.pack(side="bottom", fill="x", padx=36, pady=(0, 22))
        detail_btn = ttk.Button(actions, text="查看处理详情", style="Secondary.TButton", command=self._toggle_log)
        detail_btn.pack(side="left")
        self.detail_buttons.append(detail_btn)
        self.cancel_btn = ttk.Button(actions, text="取消处理", style="Danger.TButton", command=self._do_cancel)
        self.cancel_btn.pack(side="right")

    def _build_complete_step(self, frame: tk.Frame) -> None:
        self._page_header(
            frame,
            "报税文件已生成",
            "识别结果已整理完成，可以打开或继续处理其他文件夹",
            "第 3 步 / 3",
        )
        body = tk.Frame(frame, bg=self.SURFACE, highlightbackground=self.BORDER, highlightthickness=1)
        body.pack(fill="both", expand=True, padx=36, pady=(0, 14))
        tk.Label(body, text="✓", bg=self.GREEN_BG, fg=self.GREEN, width=3, height=1, font=("", 24, "bold")).pack(pady=(24, 0))
        tk.Label(body, text="处理完成", bg=self.SURFACE, fg=self.TEXT, font=("", 17, "bold")).pack(pady=(12, 4))
        tk.Label(body, text="Excel 已保存到软件所在目录", bg=self.SURFACE, fg=self.MUTED, font=("", 10)).pack()

        stats = tk.Frame(body, bg=self.SOFT_BG, highlightbackground=self.BORDER, highlightthickness=1)
        stats.pack(fill="x", pady=(26, 14))
        self.stat_count = self._stat(stats, "有效交易", 0)
        self.stat_date = self._stat(stats, "采用日期", 1)
        self.stat_total = self._stat(stats, "金额合计", 2)
        self.stat_total.configure(fg=self.GREEN)

        output_box = tk.Frame(body, bg=self.SOFT_BG, highlightbackground=self.BORDER, highlightthickness=1)
        output_box.pack(fill="x")
        tk.Label(output_box, text="输出文件", bg=self.SOFT_BG, fg=self.MUTED, font=("", 8, "bold")).pack(anchor="w", padx=12, pady=(10, 2))
        self.output_name = tk.Label(output_box, text="", bg=self.SOFT_BG, fg=self.TEXT, font=("", 10, "bold"), anchor="w", justify="left", wraplength=560)
        self.output_name.pack(fill="x", padx=12, pady=(0, 10))

        actions = tk.Frame(frame, bg=self.APP_BG)
        actions.pack(side="bottom", fill="x", padx=36, pady=(0, 22))
        detail_btn = ttk.Button(actions, text="查看处理详情", style="Secondary.TButton", command=self._toggle_log)
        detail_btn.pack(side="left")
        self.detail_buttons.append(detail_btn)
        ttk.Button(actions, text="处理其他文件夹", style="Secondary.TButton", command=self._reset_workflow).pack(side="right", padx=(8, 0))
        self.open_btn = ttk.Button(
            actions,
            text="打开 Excel",
            style="Primary.TButton",
            state="disabled",
            command=self._open_output,
        )
        self.open_btn.pack(side="right")

    def _stat(self, parent: tk.Frame, label: str, column: int) -> tk.Label:
        cell = tk.Frame(parent, bg=self.SOFT_BG, padx=10, pady=12)
        cell.grid(row=0, column=column, sticky="ew")
        parent.grid_columnconfigure(column, weight=1)
        value = tk.Label(cell, text="-", bg=self.SOFT_BG, fg=self.TEXT, font=("", 13, "bold"))
        value.pack()
        tk.Label(cell, text=label, bg=self.SOFT_BG, fg=self.MUTED, font=("", 8)).pack(pady=(3, 0))
        return value

    def _build_log_panel(self) -> None:
        self.log_panel = tk.Frame(self.content, bg=self.LOG_BG, height=150, highlightbackground="#263849", highlightthickness=1)
        self.log_text = tk.Text(
            self.log_panel,
            height=6,
            wrap="word",
            state="disabled",
            bg=self.LOG_BG,
            fg="#D6DEE8",
            insertbackground="white",
            relief="flat",
            highlightthickness=0,
            padx=14,
            pady=9,
            font=("Menlo", 9),
        )
        self.log_text.pack(fill="both", expand=True)

    def _render_state(self) -> None:
        for frame in self.step_frames.values():
            frame.grid_remove()
        self.step_frames[self.state.step].grid()
        self._render_steps()
        self._render_runtime_status()
        if self.state.step == "complete":
            self.stat_count.configure(text=str(self.state.count))
            self.stat_date.configure(text=self.state.date.replace("2026/", "") if self.state.date else "-")
            self.stat_total.configure(text=f"¥{self.state.total:,}")
            self.output_name.configure(text=self.state.output_path.name if self.state.output_path else "")

    def _render_steps(self) -> None:
        order = ["select", "processing", "complete"]
        current = order.index(self.state.step)
        for index, key in enumerate(order):
            badge, label, number = self.step_labels[key]
            row = self.step_rows[key]
            row_bg = self.NAV_ACTIVE if index == current else self.NAV
            row.configure(bg=row_bg, highlightthickness=1 if index == current else 0,
                          highlightbackground="#2B5674")
            label.configure(bg=row_bg)
            if index < current:
                badge.configure(text="✓", bg=self.GREEN, fg="white", relief="flat")
                label.configure(fg="white", font=("", 10))
            elif index == current:
                badge.configure(text=number, bg=self.SURFACE, fg=self.NAV, relief="flat")
                label.configure(fg="white", font=("", 10, "bold"))
            else:
                badge.configure(text=number, bg=row_bg, fg=self.NAV_MUTED, relief="flat")
                label.configure(fg=self.NAV_MUTED, font=("", 10))

    def _render_runtime_status(self) -> None:
        if self.state.runtime_status == "ready":
            self.runtime_badge.configure(
                text="OCR 就绪", bg=self.GREEN_BG, fg=self.GREEN, highlightbackground="#B8E3CC"
            )
            self.runtime_error_frame.pack_forget()
        elif self.state.runtime_status == "error":
            self.runtime_badge.configure(
                text="OCR 不可用", bg=self.RED_BG, fg=self.RED, highlightbackground="#F0CACA"
            )
            self.runtime_error_label.configure(text=self.state.runtime_error or "OCR 初始化失败")
            self.runtime_error_frame.pack(fill="x", padx=36, pady=(0, 14), before=self.tree.master)
        else:
            self.runtime_badge.configure(
                text="正在检查 OCR", bg=self.WARNING_BG, fg=self.WARNING, highlightbackground="#F0D89A"
            )
            self.runtime_error_frame.pack_forget()
        self.start_btn.configure(state="normal" if self.state.can_start else "disabled")

    def _begin_runtime_check(self) -> None:
        if self._runtime_checking:
            return
        self._runtime_checking = True
        self.state.runtime_status = "checking"
        self.state.runtime_error = None
        self.retry_btn.configure(state="disabled")
        self._render_runtime_status()

        def worker() -> None:
            try:
                runtime = self.runtime_loader()
            except Exception as exc:
                self._ui(lambda error=exc: self._runtime_failed(str(error)))
            else:
                self._ui(lambda: self._runtime_ready(runtime))

        threading.Thread(target=worker, daemon=True).start()

    def _runtime_ready(self, runtime) -> None:
        self.runtime = runtime
        self._runtime_checking = False
        self.retry_btn.configure(state="normal")
        self.state.mark_runtime_ready()
        self._render_runtime_status()

    def _runtime_failed(self, message: str) -> None:
        self.runtime = None
        self._runtime_checking = False
        self.retry_btn.configure(state="normal")
        self.state.mark_runtime_error(message)
        self._render_runtime_status()

    def _on_folder_selected(self, _event=None) -> None:
        selection = self.tree.selection()
        if selection:
            name = str(self.tree.item(selection[0], "values")[0])
            self.state.select_folder(name)
            self.selection_status.configure(text=f"已选择：{name}", fg=self.BLUE)
        else:
            self.selection_status.configure(text=self.SELECTION_HINT, fg=self.MUTED)
        self.start_btn.configure(state="normal" if self.state.can_start else "disabled")

    def _refresh(self) -> None:
        self.tree.delete(*self.tree.get_children())
        folders = scan_image_folders(self.user_dir)
        for index, (name, count) in enumerate(folders):
            self.tree.insert(
                "", "end", values=(name, f"{count} 张"),
                tags=("even" if index % 2 == 0 else "odd",),
            )
        self._render_empty_state(bool(folders))
        self.batch_count_badge.configure(text=f"{len(folders)} {self.BATCH_COUNT_SUFFIX}")
        self.folder_status.configure(text=f"共 {len(folders)} 个文件夹可处理")
        if not folders:
            self.folder_status.configure(text="没有找到含图片的文件夹")
            self.selection_status.configure(text=self.SELECTION_HINT, fg=self.MUTED)

    def _render_empty_state(self, has_folders: bool) -> None:
        if has_folders:
            self.empty_state.place_forget()
            self.tree.grid()
            self.table_scrollbar.grid()
            return
        self.tree.grid_remove()
        self.table_scrollbar.grid_remove()
        self.empty_state.place(relx=0.5, rely=0.5, anchor="center")

    def _runtime_module(self):
        """拿 report_tax 模块: 启动检查失败时 self.runtime 为空,
        但模块本身能导进来（错是 check_tesseract 报的,不是 import 失败）。"""
        if self.runtime is not None:
            return self.runtime
        try:
            return importlib.import_module("report_tax")
        except Exception as exc:
            messagebox.showerror("打不开配置", f"识别模块加载失败：{exc}")
            return None

    def _open_config_dialog(self) -> None:
        rt = self._runtime_module()
        if rt is None:
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("配置云端识别密钥")
        dlg.transient(self.root)
        dlg.resizable(False, False)
        dlg.configure(bg=self.APP_BG)
        pad = {"padx": 16, "pady": 7}
        tk.Label(dlg, text=f"填腾讯云子账号密钥,保存到程序同级目录的 {rt.TC_SECRET_FILE}",
                 bg=self.APP_BG, fg=self.MUTED, font=("", 9)).grid(row=0, column=0, columnspan=2, sticky="w", **pad)
        sid = ttk.Entry(dlg, width=46, style="Tax.TEntry")
        skey = ttk.Entry(dlg, width=46, style="Tax.TEntry")
        creds = rt._tc_credentials()
        if creds:
            sid.insert(0, creds[0])
            skey.insert(0, creds[1])
        tk.Label(dlg, text="SecretId", bg=self.APP_BG, fg=self.TEXT).grid(row=1, column=0, sticky="e", **pad)
        sid.grid(row=1, column=1, sticky="w", **pad)
        tk.Label(dlg, text="SecretKey", bg=self.APP_BG, fg=self.TEXT).grid(row=2, column=0, sticky="e", **pad)
        skey.grid(row=2, column=1, sticky="w", **pad)
        status = tk.Label(dlg, text="保存后下次识别就用新密钥", bg=self.APP_BG, fg=self.MUTED, font=("", 9))
        status.grid(row=4, column=0, columnspan=2, sticky="w", **pad)

        # ---- 第二段: 大模型兜底(可选) ----
        tk.Label(dlg, text="── 大模型兜底（可选：用来识别没见过的银行版式）",
                 bg=self.APP_BG, fg=self.MUTED, font=("", 9)).grid(row=5, column=0, columnspan=2, sticky="w", **pad)
        cfg = rt._llm_config() or ("", "", "")
        llm_base = ttk.Entry(dlg, width=46, style="Tax.TEntry")
        llm_key = ttk.Entry(dlg, width=46, style="Tax.TEntry")
        llm_model = ttk.Entry(dlg, width=46, style="Tax.TEntry")
        for entry, value in ((llm_base, cfg[0]), (llm_key, cfg[1]), (llm_model, cfg[2])):
            if value:
                entry.insert(0, value)
        for row, (label, entry) in enumerate((("Base URL", llm_base), ("API Key", llm_key),
                                              ("Model", llm_model)), start=6):
            tk.Label(dlg, text=label, bg=self.APP_BG, fg=self.TEXT).grid(row=row, column=0, sticky="e", **pad)
            entry.grid(row=row, column=1, sticky="w", **pad)
        llm_status = tk.Label(dlg, text=rt.llm_status_note(), bg=self.APP_BG, fg=self.MUTED, font=("", 9))
        llm_status.grid(row=9, column=0, columnspan=2, sticky="w", **pad)

        def save():
            try:
                path = rt.save_credentials(sid.get(), skey.get())
            except ValueError as exc:
                status.configure(text=str(exc), fg=self.RED)
                return
            self._log(f"密钥已保存到 {path.name}")
            self._log(rt.ocr_backend_note())
            status.configure(text=f"已保存：{path}", fg=self.GREEN)
            if self.state.runtime_status != "ready":
                self._begin_runtime_check()

        def test():
            status.configure(text="测试中…", fg=self.MUTED)
            dlg.update_idletasks()
            ok, message = rt.ping_cloud()
            status.configure(text=("✓ " if ok else "✕ ") + message, fg=self.GREEN if ok else self.RED)

        def save_llm():
            try:
                path = rt.save_llm_config(llm_base.get(), llm_key.get(), llm_model.get())
            except ValueError as exc:
                llm_status.configure(text=str(exc), fg=self.RED)
                return
            llm_status.configure(text=f"已保存：{path}", fg=self.GREEN)
            self._log(f"大模型兜底已配置: {llm_model.get().strip()}")

        def test_llm():
            llm_status.configure(text="测试中…", fg=self.MUTED)
            dlg.update_idletasks()
            try:
                rt.save_llm_config(llm_base.get(), llm_key.get(), llm_model.get())
            except ValueError as exc:
                llm_status.configure(text=str(exc), fg=self.RED)
                return
            ok, message = rt.ping_llm()
            llm_status.configure(text=("✓ " if ok else "✕ ") + message,
                                 fg=self.GREEN if ok else self.RED)
            if ok:
                self._log(rt.llm_status_note())

        llm_btns = tk.Frame(dlg, bg=self.APP_BG)
        llm_btns.grid(row=10, column=0, columnspan=2, sticky="e", **pad)
        ttk.Button(llm_btns, text="测试兜底", style="Secondary.TButton",
                   command=test_llm).pack(side="left", padx=4)
        ttk.Button(llm_btns, text="保存兜底设置", style="Primary.TButton",
                   command=save_llm).pack(side="left", padx=4)

        btns = tk.Frame(dlg, bg=self.APP_BG)
        btns.grid(row=3, column=0, columnspan=2, sticky="e", **pad)
        ttk.Button(btns, text="测试连接", style="Secondary.TButton", command=test).pack(side="left", padx=4)
        ttk.Button(btns, text="保存", style="Primary.TButton", command=save).pack(side="left", padx=4)
        ttk.Button(btns, text="关闭", style="Secondary.TButton", command=dlg.destroy).pack(side="left", padx=4)

    def _start(self) -> None:
        if not self.state.can_start or self.runtime is None:
            if self.state.runtime_status != "ready":
                messagebox.showwarning("提示", "OCR 尚未就绪")
            else:
                messagebox.showwarning("提示", "请先选择一个文件夹")
            return
        folder = self.user_dir / self.state.selected_folder
        if not folder.exists():
            messagebox.showerror("错误", f"文件夹不存在: {folder}")
            return
        self.state.start_processing()
        self._cancel = False
        self._clear_log()
        self._log(f"开始处理: {folder.name}")
        self._log(self.runtime.ocr_backend_note())
        self._render_state()
        threading.Thread(target=self._process, args=(folder,), daemon=True).start()

    def _process(self, folder: Path) -> None:
        try:
            images = sorted(
                path for path in folder.iterdir()
                if path.is_file() and path.suffix.lower() in IMAGE_EXTS and not path.name.startswith(".")
            )
            self._ui(lambda: self._set_progress(0, len(images)))

            all_rows = []
            for index, image in enumerate(images, 1):
                if self._cancel:
                    self._ui(self._handle_cancelled)
                    return
                self._ui(lambda name=image.name, i=index: self._set_current_image(name, i, len(images)))
                rows = self.runtime.extract_transactions(image)
                all_rows.extend(rows)
                self._ui(lambda count=len(rows): self._log(f"取得 {count} 笔"))
                for warning in [row["warn"] for row in rows if row.get("warn")]:
                    self._ui(lambda msg=warning: self._log(f"[提醒] {msg}"))

            if not all_rows:
                self._ui(lambda: self._processing_failed("没有识别到任何合格条目"))
                return

            deduped = self.runtime.dedupe(all_rows)
            dominant_date = pick_dominant_date_raw(deduped)
            target = [row for row in deduped if row["date"] == dominant_date]
            amounts = sorted(row["amount"] for row in target)
            output = self.user_dir / f"袋鼠报税{folder.name}.xlsx"
            self.runtime.fill_excel(self.runtime.find_template(), output, amounts, dominant_date)
            self._ui(lambda: self._finish_processing(output, amounts, dominant_date))
        except Exception as exc:
            self._ui(lambda error=exc: self._processing_failed(str(error)))

    def _set_progress(self, index: int, total: int) -> None:
        self.progress.configure(maximum=max(total, 1), value=index)
        self.progress_count.configure(text=f"{index} / {total}")
        percent = round(index / total * 100) if total else 0
        self.progress_percent.configure(text=f"{percent}%")

    def _set_current_image(self, name: str, index: int, total: int) -> None:
        self.process_title.configure(text=f"正在处理第 {index} 张图片")
        self.current_file.configure(text=name)
        self._set_progress(index, total)
        self._log(f"OCR: {name}")

    def _finish_processing(self, output: Path, amounts: list[int], date: str) -> None:
        self.state.complete(output, len(amounts), date, sum(amounts))
        self._log(f"已保存: {output.name}")
        self._render_state()
        self.open_btn.configure(state="normal")

    def _processing_failed(self, message: str) -> None:
        self._log(f"错误: {message}")
        messagebox.showerror("处理失败", message)
        self.state.reset()
        self._render_state()
        self._refresh()

    def _do_cancel(self) -> None:
        self._cancel = True
        self.cancel_btn.configure(state="disabled")
        self._log("正在取消...")

    def _handle_cancelled(self) -> None:
        self._log("已取消")
        self.state.reset()
        self.cancel_btn.configure(state="normal")
        self._render_state()
        self._refresh()

    def _toggle_log(self) -> None:
        self.log_visible = not self.log_visible
        if self.log_visible:
            self.log_panel.grid(row=1, column=0, sticky="nsew")
        else:
            self.log_panel.grid_remove()
        text = "收起处理详情" if self.log_visible else "查看处理详情"
        for button in self.detail_buttons:
            button.configure(text=text)

    def _reset_workflow(self) -> None:
        self.state.reset()
        self.open_btn.configure(state="disabled")
        self._set_progress(0, 0)
        self.selection_status.configure(text=self.SELECTION_HINT, fg=self.MUTED)
        self.process_title.configure(text="准备处理...")
        self.current_file.configure(text="")
        self._clear_log()
        if self.log_visible:
            self._toggle_log()
        self._refresh()
        self._render_state()

    def _open_output(self) -> None:
        if self.state.output_path is None:
            return
        try:
            open_output_file(self.state.output_path)
        except OSError as exc:
            messagebox.showerror("无法打开文件", str(exc))

    def _log(self, message: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _ui(self, callback) -> None:
        try:
            self.root.after(0, callback)
        except (RuntimeError, tk.TclError):
            pass


def main():
    root = tk.Tk()
    TaxApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
