from __future__ import annotations

import asyncio
import os
import re
import subprocess
import sys
import threading
from concurrent.futures import CancelledError as FutureCancelledError
from concurrent.futures import Future
from datetime import date, datetime
from pathlib import Path
from tkinter import (
    BOTH,
    END,
    LEFT,
    RIGHT,
    X,
    Y,
    BooleanVar,
    IntVar,
    StringVar,
    Text,
    Tk,
    filedialog,
    messagebox,
    ttk,
)
from typing import Callable, Coroutine

from .backend import (
    GUI_DOWNLOAD_WORKERS_DEFAULT,
    GUI_DOWNLOAD_WORKERS_MAX,
    GUI_DOWNLOAD_WORKERS_MIN,
    SOURCE_COLLECTION,
    SOURCE_LABELS,
    SOURCE_PRIVATE,
    SOURCE_PUBLIC,
    SOURCE_SCOPE_LABELS,
    CollectionInfo,
    DeleteProgress,
    DeleteResult,
    DownloadProgress,
    GuiBackend,
    ManifestRow,
    WorkItem,
    WorkLoadProgress,
    format_estimated_size,
    normalize_download_workers,
)


PROJECT_ROOT = Path(__file__).resolve().parents[2]
ANSI_ESCAPE = re.compile(r"\x1B(?:[@-Z\\-_]|\[[0-?]*[ -/]*[@-~])")
WORK_TYPE_FILTER_ALL = "全部类型"
WORK_TYPE_FILTERS = (WORK_TYPE_FILTER_ALL, "视频", "图集", "实况")


def parse_work_filter_date(value: str) -> date | None:
    text = value.strip()
    if not text:
        return None
    for pattern in ("%Y%m%d", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, pattern).date()
        except ValueError:
            continue
    raise ValueError("日期格式不正确，请填写 YYYYMMDD 或 YYYY-MM-DD")


class AsyncBridge:
    def __init__(self, root: Tk):
        self.root = root
        self.loop = asyncio.new_event_loop()
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()

    def _run(self) -> None:
        asyncio.set_event_loop(self.loop)
        self.loop.run_forever()

    def submit(
        self,
        coroutine: Coroutine,
        success: Callable | None = None,
        failure: Callable[[BaseException], None] | None = None,
    ) -> Future:
        future = asyncio.run_coroutine_threadsafe(coroutine, self.loop)

        def done(result: Future) -> None:
            try:
                value = result.result()
            except BaseException as error:
                if failure:
                    self.root.after(0, failure, error)
            else:
                if success:
                    self.root.after(0, success, value)

        future.add_done_callback(done)
        return future

    def stop(self) -> None:
        self.loop.call_soon_threadsafe(self.loop.stop)


class TerminalSession:
    """Runs the original terminal application inside the GUI toolbox."""

    def __init__(self, output: Callable[[str], None], stopped: Callable[[], None]):
        self.output = output
        self.stopped = stopped
        self.process: subprocess.Popen | None = None

    @staticmethod
    def command(run_command: list[str] | None = None) -> list[str]:
        return [
            sys.executable,
            "-u",
            str(PROJECT_ROOT.joinpath("main.py")),
            *(run_command or []),
        ]

    def start(self, run_command: list[str] | None = None) -> None:
        if self.process and self.process.poll() is None:
            return
        environment = os.environ.copy()
        environment["PYTHONUTF8"] = "1"
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        self.process = subprocess.Popen(
            self.command(run_command),
            cwd=PROJECT_ROOT,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            env=environment,
            creationflags=creationflags,
        )
        threading.Thread(target=self._read, daemon=True).start()

    def _read(self) -> None:
        process = self.process
        if not process or not process.stdout:
            return
        # Prompts produced by input() do not end with a newline.  Reading one
        # character at a time keeps those prompts visible instead of waiting
        # indefinitely for readline().
        for character in iter(lambda: process.stdout.read(1), ""):
            self.output(ANSI_ESCAPE.sub("", character))
        process.stdout.close()
        process.wait()
        self.stopped()

    def send(self, text: str) -> None:
        if (
            not self.process
            or self.process.poll() is not None
            or not self.process.stdin
        ):
            raise RuntimeError("全功能终端尚未启动")
        self.process.stdin.write(text + "\n")
        self.process.stdin.flush()
        self.output(f"> {text}\n")

    def stop(self) -> None:
        if self.process and self.process.poll() is None:
            self.process.terminate()


class DownloaderGUI:
    SOURCE_BY_LABEL = {label: source for source, label in SOURCE_LABELS.items()}
    ORIGINAL_FUNCTIONS = (
        ("批量下载账号作品（抖音）", "支持配置账号、手动输入链接或读取文本文件。"),
        ("批量下载链接作品（抖音）", "输入一个或多个抖音作品链接。"),
        ("获取直播拉流地址（抖音）", "输入抖音直播链接并选择清晰度。"),
        ("采集作品评论数据（抖音）", "输入作品链接并按原流程采集评论。"),
        ("批量下载合集作品（抖音）", "支持配置合集、收藏合集、手动链接或文本文件。"),
        ("采集账号详细数据（抖音）", "采集账号资料和统计信息。"),
        ("采集搜索结果数据（抖音）", "支持综合、视频、用户和直播搜索。"),
        ("采集抖音热榜数据（抖音）", "按原流程采集当前热榜。"),
        ("批量下载收藏作品（抖音）", "下载当前账号收藏的作品。"),
        ("批量下载收藏音乐（抖音）", "下载当前账号收藏的音乐。"),
        ("批量下载收藏夹作品（抖音）", "进入原收藏夹批量下载流程。"),
        ("批量下载账号作品（TikTok）", "支持配置账号、手动链接或文本文件。"),
        ("批量下载链接作品（TikTok）", "输入一个或多个 TikTok 作品链接。"),
        ("批量下载合集作品（TikTok）", "输入 TikTok 合集或作品链接。"),
        ("获取直播拉流地址（TikTok）", "输入 TikTok 直播链接。"),
        ("下载本人仅自己可见作品（抖音）", "进入原私密作品分批下载流程。"),
    )

    def __init__(self, root: Tk):
        self.root = root
        self.root.title("DouK Downloader · 本地下载工作台")
        self.root.geometry("1220x780")
        self.root.minsize(980, 680)
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.backend = GuiBackend()
        self.bridge = AsyncBridge(root)
        self.works: dict[str, WorkItem] = {}
        self.collections: dict[str, CollectionInfo] = {}
        self.manifest: list[ManifestRow] = []
        self.last_work_progress: WorkLoadProgress | None = None
        self.active_download_ids: set[str] = set()
        self.active_delete_ids: set[str] = set()
        self.busy = False
        self.active_future: Future | None = None
        self.active_operation = ""
        self.closing = False
        self._configure_style()
        self._variables()
        self._build()
        self.terminal = TerminalSession(
            lambda text: self.root.after(0, self._append_terminal, text),
            lambda: self.root.after(0, self._terminal_stopped),
        )
        self._set_busy(True, "正在初始化本地下载环境…")
        self.bridge.submit(self.backend.start(), self._ready, self._error)

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        for theme in ("vista", "clam", "default"):
            if theme in style.theme_names():
                style.theme_use(theme)
                break
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 20, "bold"))
        style.configure("Subtitle.TLabel", foreground="#52606D")
        style.configure("Accent.TButton", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure(
            "Danger.TButton",
            foreground="#B42318",
            font=("Microsoft YaHei UI", 10, "bold"),
        )
        style.configure("Treeview", rowheight=30, font=("Microsoft YaHei UI", 9))
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"))
        style.configure("Status.TLabel", foreground="#1F6F5F")

    def _variables(self) -> None:
        self.source_var = StringVar(value=SOURCE_LABELS[SOURCE_PUBLIC])
        self.collection_var = StringVar()
        self.list_pages_var = IntVar(value=0)
        self.filter_type_var = StringVar(value=WORK_TYPE_FILTER_ALL)
        self.filter_start_var = StringVar()
        self.filter_end_var = StringVar()
        self.max_pages_var = IntVar(value=0)
        self.download_workers_var = IntVar(value=GUI_DOWNLOAD_WORKERS_DEFAULT)
        self.status_var = StringVar(value="准备中")
        self.selection_var = StringVar(value="尚未加载作品")
        self.owner_url_var = StringVar()
        self.output_var = StringVar()
        self.dynamic_cover_var = BooleanVar(value=True)
        self.static_cover_var = BooleanVar(value=False)
        self.music_var = BooleanVar(value=False)
        self.original_quality_var = BooleanVar(value=False)
        self.cookie_state_var = StringVar(value="Cookie：检查中")
        self.terminal_state_var = StringVar(value="未启动")
        self.terminal_function_var = StringVar(value=self.ORIGINAL_FUNCTIONS[0][0])
        self.terminal_hint_var = StringVar(value=self.ORIGINAL_FUNCTIONS[0][1])

    def _build(self) -> None:
        shell = ttk.Frame(self.root, padding=(22, 18, 22, 16))
        shell.pack(fill=BOTH, expand=True)
        header = ttk.Frame(shell)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        ttk.Label(header, text="本地下载工作台", style="Title.TLabel").pack(
            side=LEFT
        )
        badges = ttk.Frame(header)
        badges.pack(side=RIGHT)
        ttk.Label(badges, textvariable=self.cookie_state_var).pack(side=LEFT, padx=8)
        ttk.Label(badges, text="文件名：YYYYMMDD_HHmmss_文案前10字符").pack(
            side=LEFT, padx=8
        )

        self.notebook = ttk.Notebook(shell)
        self.notebook.grid(row=1, column=0, sticky="nsew")
        self.download_tab = ttk.Frame(self.notebook, padding=16)
        self.terminal_tab = ttk.Frame(self.notebook, padding=16)
        self.settings_tab = ttk.Frame(self.notebook, padding=16)
        self.guide_tab = ttk.Frame(self.notebook, padding=18)
        self.notebook.add(self.download_tab, text="  下载中心  ")
        self.notebook.add(self.terminal_tab, text="  全部原功能  ")
        self.notebook.add(self.settings_tab, text="  设置  ")
        self.notebook.add(self.guide_tab, text="  使用说明  ")
        self._build_download_tab()
        self._build_terminal_tab()
        self._build_settings_tab()
        self._build_guide_tab()

        status = ttk.Frame(shell)
        status.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        self.progress = ttk.Progressbar(status, mode="indeterminate", length=260)
        self.progress.pack(side=LEFT)
        ttk.Label(status, textvariable=self.status_var, style="Status.TLabel").pack(
            side=LEFT, padx=12
        )
        shell.columnconfigure(0, weight=1)
        shell.rowconfigure(1, weight=1)

    def _build_download_tab(self) -> None:
        controls = ttk.LabelFrame(self.download_tab, text="作品来源", padding=12)
        controls.pack(fill=X)
        ttk.Label(controls, text="来源").grid(row=0, column=0, sticky="w")
        self.source_box = ttk.Combobox(
            controls,
            textvariable=self.source_var,
            values=list(self.SOURCE_BY_LABEL),
            state="readonly",
            width=16,
        )
        self.source_box.grid(row=0, column=1, padx=(8, 18), sticky="w")
        self.source_box.bind("<<ComboboxSelected>>", self._source_changed)
        ttk.Label(controls, text="收藏夹").grid(row=0, column=2, sticky="w")
        self.collection_box = ttk.Combobox(
            controls,
            textvariable=self.collection_var,
            state="disabled",
            width=28,
        )
        self.collection_box.grid(row=0, column=3, padx=(8, 8), sticky="ew")
        self.collection_box.bind("<<ComboboxSelected>>", lambda _: self.load_works())
        self.refresh_collections_button = ttk.Button(
            controls,
            text="刷新收藏夹",
            command=lambda: self.load_collections(force_refresh=True),
            state="disabled",
        )
        self.refresh_collections_button.grid(row=0, column=4, padx=(0, 18))
        ttk.Label(controls, text="读取页数（0=全部）").grid(
            row=0, column=5, sticky="w"
        )
        self.list_pages_spinbox = ttk.Spinbox(
            controls,
            from_=0,
            to=999,
            textvariable=self.list_pages_var,
            width=6,
        )
        self.list_pages_spinbox.grid(row=0, column=6, padx=(8, 18))
        self.load_button = ttk.Button(
            controls,
            text="刷新作品",
            style="Accent.TButton",
            command=lambda: self.load_works(force_refresh=True),
        )
        self.load_button.grid(row=0, column=7)
        self.stop_button = ttk.Button(
            controls,
            text="停止当前任务",
            command=self.stop_current_task,
            state="disabled",
        )
        self.stop_button.grid(row=0, column=8, padx=(10, 0))
        controls.columnconfigure(3, weight=1)

        filters = ttk.Frame(controls)
        filters.grid(row=1, column=0, columnspan=9, sticky="ew", pady=(12, 0))
        ttk.Label(filters, text="加载条件").pack(side=LEFT)
        self.filter_type_box = ttk.Combobox(
            filters,
            textvariable=self.filter_type_var,
            values=WORK_TYPE_FILTERS,
            state="readonly",
            width=10,
        )
        self.filter_type_box.pack(side=LEFT, padx=(8, 16))
        ttk.Label(filters, text="开始日期").pack(side=LEFT)
        self.filter_start_entry = ttk.Entry(
            filters,
            textvariable=self.filter_start_var,
            width=12,
        )
        self.filter_start_entry.pack(side=LEFT, padx=(8, 16))
        ttk.Label(filters, text="结束日期").pack(side=LEFT)
        self.filter_end_entry = ttk.Entry(
            filters,
            textvariable=self.filter_end_var,
            width=12,
        )
        self.filter_end_entry.pack(side=LEFT, padx=(8, 8))
        ttk.Label(
            filters,
            text="格式：YYYYMMDD；填写后点“刷新作品”",
        ).pack(side=LEFT, padx=(0, 16))
        self.clear_filter_button = ttk.Button(
            filters,
            text="清空条件",
            command=self.clear_load_filters,
        )
        self.clear_filter_button.pack(side=LEFT, padx=(8, 0))

        table_frame = ttk.Frame(self.download_tab)
        table_frame.pack(fill=BOTH, expand=True, pady=(14, 10))
        columns = (
            "time",
            "visibility",
            "type",
            "author",
            "desc",
            "size",
            "status",
            "id",
        )
        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="extended",
        )
        definitions = {
            "time": ("发布时间", 145, False),
            "visibility": ("可见性", 100, False),
            "type": ("类型", 65, False),
            "author": ("作者", 90, False),
            "desc": ("文案", 270, True),
            "size": ("估算大小", 110, False),
            "status": ("任务状态", 180, False),
            "id": ("作品 ID", 160, False),
        }
        for key, (label, width, stretch) in definitions.items():
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width, minwidth=60, stretch=stretch)
        scrollbar = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=self.tree.yview,
        )
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side=LEFT, fill=BOTH, expand=True)
        scrollbar.pack(side=RIGHT, fill=Y)
        self.tree.bind("<<TreeviewSelect>>", lambda _: self._selection_changed())

        actions = ttk.Frame(self.download_tab)
        actions.pack(fill=X)
        ttk.Label(actions, textvariable=self.selection_var).pack(side=LEFT)
        ttk.Button(actions, text="全选", command=self.select_all).pack(
            side=RIGHT, padx=(8, 0)
        )
        ttk.Button(actions, text="清除选择", command=self.clear_selection).pack(
            side=RIGHT, padx=(8, 0)
        )
        ttk.Button(actions, text="导出 Excel 清单", command=self.export_manifest).pack(
            side=RIGHT, padx=(8, 0)
        )
        self.download_button = ttk.Button(
            actions,
            text="下载选中作品",
            style="Accent.TButton",
            command=self.download_selected,
        )
        self.download_button.pack(side=RIGHT, padx=(8, 0))
        self.delete_button = ttk.Button(
            actions,
            text="删除抖音原作品",
            style="Danger.TButton",
            command=self.delete_selected,
        )
        self.delete_button.pack(side=RIGHT, padx=(8, 0))
        self.estimate_button = ttk.Button(
            actions,
            text="估算选中大小",
            command=self.estimate_selected,
        )
        self.estimate_button.pack(side=RIGHT, padx=(8, 0))

    def _build_terminal_tab(self) -> None:
        intro = ttk.Frame(self.terminal_tab)
        intro.pack(fill=X, pady=(0, 10))
        ttk.Label(
            intro,
            text="原项目全部有效功能",
            font=("Microsoft YaHei UI", 14, "bold"),
        ).pack(side=LEFT)
        ttk.Label(intro, textvariable=self.terminal_state_var).pack(side=RIGHT)
        ttk.Label(
            self.terminal_tab,
            text=(
                "选择功能后可直接进入对应原流程。下面仍保留原终端提示和输入，确保全部有效功能"
                "及其高级参数不丢失。"
            ),
            style="Subtitle.TLabel",
            wraplength=1000,
        ).pack(fill=X, pady=(0, 10))
        navigator = ttk.LabelFrame(
            self.terminal_tab,
            text="功能导航",
            padding=10,
        )
        navigator.pack(fill=X, pady=(0, 10))
        function_box = ttk.Combobox(
            navigator,
            textvariable=self.terminal_function_var,
            values=[name for name, _hint in self.ORIGINAL_FUNCTIONS],
            state="readonly",
            width=38,
        )
        function_box.pack(side=LEFT)
        function_box.bind("<<ComboboxSelected>>", self._terminal_function_changed)
        ttk.Button(
            navigator,
            text="启动所选功能",
            style="Accent.TButton",
            command=self.start_selected_terminal_function,
        ).pack(side=LEFT, padx=(10, 0))
        ttk.Label(
            navigator,
            textvariable=self.terminal_hint_var,
            style="Subtitle.TLabel",
        ).pack(side=LEFT, padx=(14, 0))
        terminal_frame = ttk.Frame(self.terminal_tab)
        terminal_frame.pack(fill=BOTH, expand=True)
        self.terminal_output = Text(
            terminal_frame,
            bg="#111827",
            fg="#D1FAE5",
            insertbackground="#FFFFFF",
            font=("Cascadia Mono", 10),
            padx=12,
            pady=12,
            wrap="word",
            state="disabled",
        )
        terminal_scroll = ttk.Scrollbar(
            terminal_frame, orient="vertical", command=self.terminal_output.yview
        )
        self.terminal_output.configure(yscrollcommand=terminal_scroll.set)
        self.terminal_output.pack(side=LEFT, fill=BOTH, expand=True)
        terminal_scroll.pack(side=RIGHT, fill=Y)
        entry_row = ttk.Frame(self.terminal_tab)
        entry_row.pack(fill=X, pady=(10, 0))
        self.terminal_input = ttk.Entry(entry_row)
        self.terminal_input.pack(side=LEFT, fill=X, expand=True)
        self.terminal_input.bind("<Return>", lambda _: self.send_terminal())
        ttk.Button(entry_row, text="发送", command=self.send_terminal).pack(
            side=LEFT, padx=(8, 0)
        )
        ttk.Button(entry_row, text="启动", command=self.start_terminal).pack(
            side=LEFT, padx=(8, 0)
        )
        ttk.Button(entry_row, text="停止", command=self.stop_terminal).pack(
            side=LEFT, padx=(8, 0)
        )

    def _build_settings_tab(self) -> None:
        form = ttk.Frame(self.settings_tab)
        form.pack(fill=BOTH, expand=True)
        ttk.Label(form, text="抖音 Cookie").grid(row=0, column=0, sticky="nw", pady=8)
        self.cookie_text = Text(form, height=7, wrap="word", font=("Cascadia Mono", 9))
        self.cookie_text.grid(
            row=0,
            column=1,
            columnspan=3,
            sticky="nsew",
            padx=(14, 0),
            pady=8,
        )
        ttk.Label(form, text="本人主页链接").grid(row=1, column=0, sticky="w", pady=8)
        ttk.Entry(form, textvariable=self.owner_url_var).grid(
            row=1, column=1, columnspan=3, sticky="ew", padx=(14, 0), pady=8
        )
        ttk.Label(form, text="下载根目录").grid(row=2, column=0, sticky="w", pady=8)
        ttk.Entry(form, textvariable=self.output_var).grid(
            row=2, column=1, columnspan=2, sticky="ew", padx=(14, 8), pady=8
        )
        ttk.Button(form, text="选择目录", command=self.choose_output).grid(
            row=2, column=3, sticky="ew", pady=8
        )
        ttk.Label(form, text="下载内容").grid(row=3, column=0, sticky="nw", pady=8)
        toggles = ttk.Frame(form)
        toggles.grid(row=3, column=1, columnspan=3, sticky="w", padx=(14, 0), pady=8)
        ttk.Checkbutton(
            toggles, text="动态封面", variable=self.dynamic_cover_var
        ).pack(side=LEFT, padx=(0, 18))
        ttk.Checkbutton(
            toggles, text="静态封面", variable=self.static_cover_var
        ).pack(side=LEFT, padx=(0, 18))
        ttk.Checkbutton(toggles, text="音乐", variable=self.music_var).pack(
            side=LEFT, padx=(0, 18)
        )
        ttk.Checkbutton(
            toggles, text="尝试原画", variable=self.original_quality_var
        ).pack(side=LEFT)
        ttk.Label(form, text="原功能最多页数（0=不限）").grid(
            row=4, column=0, sticky="w", pady=8
        )
        ttk.Spinbox(
            form,
            from_=0,
            to=99999,
            textvariable=self.max_pages_var,
            width=10,
        ).grid(row=4, column=1, sticky="w", padx=(14, 0), pady=8)
        ttk.Label(form, text="同时下载文件数").grid(
            row=5, column=0, sticky="w", pady=8
        )
        ttk.Spinbox(
            form,
            from_=GUI_DOWNLOAD_WORKERS_MIN,
            to=GUI_DOWNLOAD_WORKERS_MAX,
            textvariable=self.download_workers_var,
            width=10,
        ).grid(row=5, column=1, sticky="w", padx=(14, 0), pady=8)
        ttk.Label(
            form,
            text="默认 6；建议 4～8，网络不稳定时调低",
            style="Subtitle.TLabel",
        ).grid(row=5, column=2, columnspan=2, sticky="w", padx=(8, 0), pady=8)
        ttk.Label(
            form,
            text=(
                "Cookie 只保存在本机 Volume/settings.json。私密作品需要创作者中心仍有效的登录态。"
                "作品按作者建立目录；每个图集另建日期文案子目录，图片使用两位序号。"
            ),
            style="Subtitle.TLabel",
            wraplength=820,
        ).grid(row=6, column=1, columnspan=3, sticky="w", padx=(14, 0), pady=(8, 18))
        ttk.Button(
            form,
            text="保存并应用设置",
            style="Accent.TButton",
            command=self.save_settings,
        ).grid(row=7, column=1, sticky="w", padx=(14, 0))
        form.columnconfigure(1, weight=1)
        form.columnconfigure(2, weight=1)
        form.rowconfigure(0, weight=1)

    def _build_guide_tab(self) -> None:
        guide = Text(
            self.guide_tab,
            wrap="word",
            font=("Microsoft YaHei UI", 10),
            relief="flat",
            padx=18,
            pady=16,
        )
        guide.pack(fill=BOTH, expand=True)
        guide.insert(
            "1.0",
            """快速开始

1. 在“设置”页粘贴抖音 Cookie，填写本人主页链接，并选择下载目录。
2. 回到“下载中心”，选择个人作品、私密作品或个人收藏夹。读取页数填 0 表示全部。
3. 单击一行是单选；按 Ctrl / Shift 可多选，也可以使用“全选”。
4. 下载前可点击“估算选中大小”。表格和底部会显示估算总量，随后可先导出 Excel 清单。
5. 点击“下载选中作品”。程序会按作者建立文件夹，并自动生成 Excel 下载清单。
6. 在个人作品或私密作品中，可点击“删除抖音原作品”永久删除线上原作；本地文件不受影响。
7. 加载、估算、下载或删除过程中可点击“停止当前任务”。

列表读取

GUI 使用快速列表接口，不采用原终端批量采集时的随机请求等待。本人作品会在本次运行中缓存，公开与私密作品之间切换会直接复用；需要重新从接口读取时点击“刷新作品”。后续页只追加新行，不会反复重建整张作品表。接口提供总数时显示“当前 / 总数”和百分比进度；未提供总数时显示当前数量、页码以及是否仍有下一页。加载结束后会明确显示最终数量。

刷新作品前可设置“全部类型 / 视频 / 图集 / 实况”和开始、结束日期作为加载条件；日期支持 YYYYMMDD 或 YYYY-MM-DD，起止日期均包含当天。程序逐页读取时只显示符合条件的作品；设置开始日期后，读到更早作品即停止后续分页。类型条件需要读取每页后判断，因为抖音接口不提供媒体类型参数。修改或清空条件后再次点击“刷新作品”生效。

下载进度

作品列表的“任务状态”列会实时显示等待处理、下载中、已完成、已跳过、部分失败、失败或已停止。图集、实况以及启用了封面或音乐的作品还会显示单个作品内部“当前文件 / 文件总数”。窗口底部显示作品总体“已处理 / 总数”以及完成、跳过、失败数量。失败原因同时写入列表和 Excel 清单。

设置页可将“同时下载文件数”设为 1～12，默认 6。不同作者或保存目录会同时推进，但视频、图片、实况、封面和音乐合计不会超过该上限。通常建议 4～8；如果频繁超时或断连，请调低并发。

Excel 清单还会记录作品接口返回的播放量、点赞数、评论数、收藏数和分享数。数值为 0 时保留 0；接口没有提供的统计项保持空白。这里的“评论数”是数量，不包含评论正文；评论正文仍使用“全部原功能”中的评论采集功能。

永久删除线上原作品

个人作品、私密作品以及收藏夹中的本人作品都可以永久删除。收藏夹来源不再依赖可能缺失或不一致的本地作者字段，而是直接把选中的作品 ID 提交给抖音官网；本人作品可正常删除，非本人作品由官网拒绝并显示失败。这不是“移出收藏夹”，而是永久删除本人抖音原作品。程序不会检查作品是否已经下载，也不会删除本地文件；确认后会等待抖音官网作品列表完成加载，主动进入“批量管理”，再调用官网批量删除能力。官网每次最多接收 50 个作品 ID，程序会自动拆成多批，因此 GUI 不受官网人工选择 100 条的限制。任务状态会逐项显示已删除、删除失败或删除结果未知。程序不会自动重试结果未知的批次，请刷新作品列表核对。停止任务会阻止后续批次；正在提交的一批可能已经生效，需要刷新确认。

文件规则

视频：YYYYMMDD_HHmmss_文案前10字符.mp4
图集目录：YYYYMMDD_HHmmss_文案前10字符
目录内图片：YYYYMMDD_HHmmss_文案前10字符_01.jpeg、_02.jpeg…
实况：同样使用两位序号，并依据媒体真实类型保存图片或视频。
动态封面：可在“设置”页独立开启或关闭。

全部原功能

“全部原功能”页提供 16 项功能导航，选择后可直接进入对应原流程。下方保留终端提示和输入，用于填写链接、范围、清晰度等原功能参数，确保账号批量下载、链接下载、直播、评论、合集、用户信息、搜索、热榜、收藏音乐以及 TikTok 等进阶能力不丢失。main.py 仍可直接从终端启动。

提示

只下载自己有权访问和保存的内容。私密作品依赖当前账号的创作者中心登录态；如果出现 403，请刷新登录后更新 Cookie。下载记录开启时，已经成功保存的作品会自动跳过。
""",
        )
        guide.configure(state="disabled")

    def _ready(self, preferences: dict) -> None:
        self._set_busy(False, "就绪")
        self._apply_preferences(preferences)

    def _apply_preferences(self, values: dict) -> None:
        self.cookie_text.delete("1.0", END)
        self.cookie_text.insert("1.0", values.get("cookie", ""))
        self.owner_url_var.set(values.get("owner_url", ""))
        self.output_var.set(values.get("output_root", ""))
        self.dynamic_cover_var.set(values.get("dynamic_cover", True))
        self.static_cover_var.set(values.get("static_cover", False))
        self.music_var.set(values.get("music", False))
        self.original_quality_var.set(values.get("original_quality", False))
        self.download_workers_var.set(
            normalize_download_workers(values.get("download_workers"))
        )
        self.max_pages_var.set(int(values.get("max_pages") or 0))
        self.cookie_state_var.set(
            "Cookie：已就绪" if values.get("cookie_ready") else "Cookie：需要设置"
        )

    def _set_busy(
        self, state: bool, text: str, *, cancellable: bool = False
    ) -> None:
        self.busy = state
        self.status_var.set(text)
        self.source_box.configure(state="disabled" if state else "readonly")
        self.list_pages_spinbox.configure(state="disabled" if state else "normal")
        self.filter_type_box.configure(state="disabled" if state else "readonly")
        self.filter_start_entry.configure(state="disabled" if state else "normal")
        self.filter_end_entry.configure(state="disabled" if state else "normal")
        self.clear_filter_button.configure(state="disabled" if state else "normal")
        self.load_button.configure(state="disabled" if state else "normal")
        self.download_button.configure(state="disabled" if state else "normal")
        self.estimate_button.configure(state="disabled" if state else "normal")
        delete_enabled = not state
        self.delete_button.configure(state="normal" if delete_enabled else "disabled")
        collection_enabled = not state and self._source() == SOURCE_COLLECTION
        self.collection_box.configure(
            state="readonly" if collection_enabled else "disabled"
        )
        self.refresh_collections_button.configure(
            state="normal" if collection_enabled else "disabled"
        )
        self.stop_button.configure(
            state="normal" if state and cancellable else "disabled"
        )
        if state:
            self.progress.stop()
            self.progress.configure(mode="indeterminate", maximum=100, value=0)
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.configure(mode="indeterminate", maximum=100, value=0)

    def _submit_cancellable(
        self,
        coroutine: Coroutine,
        success: Callable,
        operation: str,
    ) -> Future:
        holder: dict[str, Future] = {}

        def succeeded(value) -> None:
            future = holder.get("future")
            if self.active_future is future:
                self.active_future = None
                self.active_operation = ""
            if not self.closing:
                success(value)

        def failed(error: BaseException) -> None:
            future = holder.get("future")
            if self.active_future is future:
                self.active_future = None
                self.active_operation = ""
            if self.closing:
                return
            if isinstance(error, (asyncio.CancelledError, FutureCancelledError)):
                self._set_busy(False, f"已停止：{operation}")
                if operation.startswith("加载") and self.works:
                    self.selection_var.set(
                        f"已停止加载，保留已显示的 {len(self.works)} 个作品"
                    )
                elif operation.startswith("下载"):
                    stopped = 0
                    for item in self.works.values():
                        if (
                            item.id in self.active_download_ids
                            and item.download_status.startswith(("等待", "下载中"))
                        ):
                            item.download_status = "已停止"
                            stopped += 1
                    self._refresh_download_statuses()
                    self.selection_var.set(
                        f"下载已停止，{stopped} 个未完成作品已标记为“已停止”"
                    )
                    self.active_download_ids.clear()
                elif operation.startswith("删除"):
                    stopped = 0
                    unknown = 0
                    for item in self.works.values():
                        if item.id not in self.active_delete_ids:
                            continue
                        if item.download_status.startswith("正在删除"):
                            item.download_status = (
                                "删除结果未知：任务已停止，请刷新作品列表核对"
                            )
                            unknown += 1
                        elif item.download_status.startswith("等待删除"):
                            item.download_status = "已停止：未执行删除"
                            stopped += 1
                    self._refresh_download_statuses()
                    self.selection_var.set(
                        f"删除已停止：{stopped} 个未执行，{unknown} 个结果未知"
                    )
                    self.active_delete_ids.clear()
                return
            if operation.startswith("删除"):
                failed_count = 0
                unknown = 0
                for item in self.works.values():
                    if item.id not in self.active_delete_ids:
                        continue
                    if item.download_status.startswith("正在删除"):
                        item.download_status = (
                            "删除结果未知：任务异常中断，请刷新作品列表核对"
                        )
                        unknown += 1
                    elif item.download_status.startswith("等待删除"):
                        item.download_status = "删除失败：任务未能提交"
                        failed_count += 1
                self._refresh_download_statuses()
                self.selection_var.set(
                    f"删除任务异常：{failed_count} 个未提交，{unknown} 个结果未知"
                )
                self.active_delete_ids.clear()
            self._error(error)

        future = self.bridge.submit(coroutine, succeeded, failed)
        holder["future"] = future
        self.active_future = future
        self.active_operation = operation
        return future

    def stop_current_task(self) -> None:
        future = self.active_future
        operation = self.active_operation or "当前任务"
        if not future or future.done():
            self._set_busy(False, "当前没有可停止的任务")
            return
        self.stop_button.configure(state="disabled")
        self.status_var.set(f"正在停止：{operation}…")
        if not future.cancel():
            self.status_var.set(f"{operation}即将结束，请稍候…")

    def _error(self, error: BaseException) -> None:
        self._set_busy(False, "操作未完成")
        messagebox.showerror("操作失败", str(error) or repr(error), parent=self.root)

    def _source(self) -> str:
        return self.SOURCE_BY_LABEL[self.source_var.get()]

    def _source_changed(self, _event=None) -> None:
        if self.busy:
            return
        collection = self._source() == SOURCE_COLLECTION
        self.collection_box.configure(state="readonly" if collection else "disabled")
        self.refresh_collections_button.configure(
            state="normal" if collection else "disabled"
        )
        self.delete_button.configure(state="normal")
        self._clear_tree()
        if collection:
            self.load_collections()
        else:
            # Public and private works share the same Creator Center response.
            # The backend cache makes switching between them immediate.
            self.load_works()

    def load_collections(self, *, force_refresh: bool = False) -> None:
        if self.busy:
            return
        operation = "读取个人收藏夹"
        self._set_busy(True, f"正在{operation}…", cancellable=True)
        self._submit_cancellable(
            self.backend.load_collections(force_refresh=force_refresh),
            lambda collections: self._collections_loaded(
                collections,
                force_refresh=force_refresh,
            ),
            operation,
        )

    def _collections_loaded(
        self,
        collections: list[CollectionInfo],
        *,
        force_refresh: bool = False,
    ) -> None:
        self._set_busy(False, f"已读取 {len(collections)} 个收藏夹")
        self.collections = {item.name: item for item in collections}
        names = list(self.collections)
        self.collection_box.configure(values=names)
        if names:
            self.collection_var.set(names[0])
            self.load_works(force_refresh=force_refresh)
        else:
            self.collection_var.set("")
            messagebox.showinfo("收藏夹", "当前账号没有可用收藏夹", parent=self.root)

    def load_works(self, *, force_refresh: bool = False) -> None:
        if self.busy:
            return
        source = self._source()
        pages = max(self.list_pages_var.get(), 0)
        try:
            start_date = parse_work_filter_date(self.filter_start_var.get())
            end_date = parse_work_filter_date(self.filter_end_var.get())
            if start_date and end_date and start_date > end_date:
                raise ValueError("开始日期不能晚于结束日期")
        except ValueError as error:
            messagebox.showwarning("加载条件", str(error), parent=self.root)
            return
        selected_type = self.filter_type_var.get()
        media_type = "" if selected_type == WORK_TYPE_FILTER_ALL else selected_type
        operation = f"加载{SOURCE_LABELS[source]}"
        self.last_work_progress = None
        self._set_busy(True, f"正在{operation}…", cancellable=True)
        if source == SOURCE_COLLECTION:
            collection = self.collections.get(self.collection_var.get())
            if not collection:
                self._set_busy(False, "请选择收藏夹")
                return
            self._clear_tree()
            task = self.backend.load_collection_works(
                collection.id,
                pages,
                media_type=media_type,
                start_date=start_date,
                end_date=end_date,
                expected_total=collection.count or None,
                force_refresh=force_refresh,
                progress=lambda state: self.root.after(
                    0,
                    self._works_progress,
                    state,
                    operation,
                ),
            )
        else:
            self._clear_tree()
            task = self.backend.load_owner_works(
                source,
                pages,
                media_type=media_type,
                start_date=start_date,
                end_date=end_date,
                force_refresh=force_refresh,
                progress=lambda state: self.root.after(
                    0,
                    self._works_progress,
                    state,
                    operation,
                ),
            )
        self._submit_cancellable(task, self._works_loaded, operation)

    def _clear_tree(self) -> None:
        self.works.clear()
        for row in self.tree.get_children():
            self.tree.delete(row)
        self.selection_var.set("尚未加载作品")

    def clear_load_filters(self) -> None:
        if self.busy:
            return
        self.filter_type_var.set(WORK_TYPE_FILTER_ALL)
        self.filter_start_var.set("")
        self.filter_end_var.set("")
        self.selection_var.set("加载条件已清空；点击“刷新作品”重新加载全部作品")

    def _works_loaded(self, works: list[WorkItem]) -> None:
        source = self._source()
        scope = SOURCE_SCOPE_LABELS[source]
        excluded = (
            self.last_work_progress.excluded_count
            if self.last_work_progress
            else 0
        )
        excluded_text = ""
        if source in {SOURCE_PUBLIC, SOURCE_PRIVATE}:
            other = "私密作品" if source == SOURCE_PUBLIC else "公开作品"
            excluded_text = f"，已排除{other} {excluded} 个"
        filter_excluded = (
            self.last_work_progress.filter_excluded_count
            if self.last_work_progress
            else 0
        )
        if filter_excluded:
            excluded_text += f"，加载条件排除 {filter_excluded} 个"
        limited = bool(
            self.last_work_progress
            and self.last_work_progress.page_limit
            and self.last_work_progress.more_available
        )
        if limited:
            text = (
                f"已达到读取页数限制：当前{scope} {len(works)} 个"
                f"{excluded_text}，接口仍有下一页"
            )
        elif self.last_work_progress and self.last_work_progress.stopped_by_start_date:
            text = (
                f"加载完成：{scope}符合条件 {len(works)} 个{excluded_text}，"
                "已读到开始日期并停止继续读取更早作品"
            )
        else:
            text = f"加载完成：{scope}共 {len(works)} 个{excluded_text}"
        self._set_busy(False, text)
        self._render_works(works)
        self.selection_var.set(f"{text}，可单选或多选")

    def _works_progress(
        self,
        state: WorkLoadProgress,
        operation: str,
    ) -> None:
        if not self.busy or self.closing:
            return
        self.last_work_progress = state
        self._render_works(state.items)
        source = self._source()
        scope = SOURCE_SCOPE_LABELS[source]
        page_text = f"第 {state.page} 页"
        if state.page_limit:
            page_text += f" / 最多 {state.page_limit} 页"
        if state.total_count:
            current = min(state.fetched_count, state.total_count)
            self.progress.stop()
            self.progress.configure(
                mode="determinate",
                maximum=state.total_count,
                value=current,
            )
            if state.fetched_count == len(state.items):
                detail = f"已加载 {len(state.items)} / {state.total_count} 个"
            else:
                detail = (
                    f"账号数据 {state.fetched_count} / {state.total_count}，"
                    f"当前符合加载条件 {len(state.items)} 个"
                )
        else:
            if source in {SOURCE_PUBLIC, SOURCE_PRIVATE}:
                other = "私密作品" if source == SOURCE_PUBLIC else "公开作品"
                detail = (
                    f"账号数据已读取 {state.fetched_count} 个，"
                    f"当前{scope} {len(state.items)} 个（符合加载条件），"
                    f"已排除{other} {state.excluded_count} 个"
                )
                if state.filter_excluded_count:
                    detail += f"，加载条件排除 {state.filter_excluded_count} 个"
            elif state.fetched_count == len(state.items):
                detail = f"已加载 {len(state.items)} 个（接口未提供总数）"
            else:
                detail = (
                    f"账号数据已读取 {state.fetched_count} 个（总数未知），"
                    f"当前符合加载条件 {len(state.items)} 个"
                )
        if state.stopped_by_start_date:
            tail = "已达到开始日期，停止读取更早作品"
        else:
            tail = "仍有下一页" if state.more_available else "已读到最后一页"
        message = f"{operation}：{detail}，{page_text}，{tail}"
        self.status_var.set(message)
        self.selection_var.set(message)

    def _render_works(self, works: list[WorkItem]) -> None:
        rows = [(f"{item.id}:{index}", item) for index, item in enumerate(works)]
        desired_keys = [key for key, _item in rows]
        existing_keys = list(self.tree.get_children())

        # Progress callbacks contain every item fetched so far.  Keep the
        # already-rendered prefix and only append the new page; repeatedly
        # deleting and reinserting thousands of rows makes Tk noticeably lag.
        append_from = len(existing_keys)
        if desired_keys[:append_from] != existing_keys:
            for row in existing_keys:
                self.tree.delete(row)
            append_from = 0

        self.works.clear()
        self.works.update(rows)
        for key, item in rows[append_from:]:
            self.tree.insert(
                "",
                END,
                iid=key,
                values=(
                    item.create_time,
                    "仅自己可见" if item.private else "公开",
                    item.media_type,
                    item.author,
                    item.description,
                    format_estimated_size(
                        item.estimated_bytes,
                        item.unknown_size_files,
                    ),
                    item.download_status,
                    item.id,
                ),
            )
        self.selection_var.set(f"已显示 {len(works)} 个作品，可单选或多选")

    def _selection_changed(self) -> None:
        selected = self._selected()
        count = len(selected)
        estimated = [item for item in selected if item.estimated_bytes is not None]
        if estimated:
            total_bytes = sum(item.estimated_bytes or 0 for item in estimated)
            unknown_files = sum(item.unknown_size_files for item in estimated)
            size_text = format_estimated_size(total_bytes, unknown_files)
            pending = count - len(estimated)
            suffix = f"，另有 {pending} 个未估算" if pending else ""
            self.selection_var.set(
                f"已选择 {count} / {len(self.works)} 个作品，合计 {size_text}{suffix}"
            )
            return
        self.selection_var.set(f"已选择 {count} / {len(self.works)} 个作品")

    def select_all(self) -> None:
        self.tree.selection_set(self.tree.get_children())

    def clear_selection(self) -> None:
        self.tree.selection_remove(self.tree.selection())

    def _selected(self) -> list[WorkItem]:
        return [self.works[key] for key in self.tree.selection() if key in self.works]

    def _set_download_status(self, work_id: str, value: str) -> None:
        for key, item in self.works.items():
            if item.id == work_id:
                item.download_status = value
                self.tree.set(key, "status", value)

    def _refresh_download_statuses(self) -> None:
        for key, item in self.works.items():
            self.tree.set(key, "status", item.download_status)

    def estimate_selected(self) -> None:
        if self.busy:
            return
        selected = self._selected()
        if not selected:
            messagebox.showwarning("选择作品", "请至少选择一个作品", parent=self.root)
            return
        source = self._source()
        collection = (
            self.collections.get(self.collection_var.get())
            if source == SOURCE_COLLECTION
            else None
        )
        operation = f"估算 {len(selected)} 个作品大小"
        self._set_busy(True, f"正在{operation}…", cancellable=True)
        self._submit_cancellable(
            self.backend.estimate_selected(
                selected,
                source=source,
                collection=collection,
                dynamic_cover=self.dynamic_cover_var.get(),
                static_cover=self.static_cover_var.get(),
                music=self.music_var.get(),
                original_quality=self.original_quality_var.get(),
            ),
            self._estimation_finished,
            operation,
        )

    def _estimation_finished(self, rows: list[ManifestRow]) -> None:
        by_id = {row.work_id: row for row in rows}
        for key, item in self.works.items():
            if row := by_id.get(item.id):
                item.estimated_bytes = row.estimated_bytes
                item.unknown_size_files = row.unknown_size_files
                self.tree.set(
                    key,
                    "size",
                    format_estimated_size(
                        row.estimated_bytes,
                        row.unknown_size_files,
                    ),
                )
        self.manifest = rows
        total_bytes = sum(row.estimated_bytes or 0 for row in rows)
        unknown_files = sum(row.unknown_size_files for row in rows)
        total_text = format_estimated_size(total_bytes, unknown_files)
        self._set_busy(False, f"估算完成：{len(rows)} 个作品，合计 {total_text}")
        self._selection_changed()

    def download_selected(self) -> None:
        if self.busy:
            return
        selected = self._selected()
        if not selected:
            messagebox.showwarning("选择作品", "请至少选择一个作品", parent=self.root)
            return
        source = self._source()
        collection = (
            self.collections.get(self.collection_var.get())
            if source == SOURCE_COLLECTION
            else None
        )
        download_workers = normalize_download_workers(
            self.download_workers_var.get()
        )
        self.download_workers_var.set(download_workers)
        self.active_download_workers = download_workers
        operation = f"下载 {len(selected)} 个作品（并发 {download_workers}）"
        self.active_download_ids = {item.id for item in selected}
        for item in selected:
            self._set_download_status(item.id, "等待处理")
        self._set_busy(True, f"正在{operation}…", cancellable=True)
        self.progress.stop()
        self.progress.configure(mode="determinate", maximum=len(selected), value=0)
        self.selection_var.set(f"下载准备中：0 / {len(selected)} 个作品")
        self._submit_cancellable(
            self.backend.download_selected(
                selected,
                source=source,
                collection=collection,
                dynamic_cover=self.dynamic_cover_var.get(),
                static_cover=self.static_cover_var.get(),
                music=self.music_var.get(),
                original_quality=self.original_quality_var.get(),
                download_workers=download_workers,
                progress=lambda state: self.root.after(
                    0,
                    self._download_progress,
                    state,
                ),
            ),
            self._download_finished,
            operation,
        )

    def _download_progress(self, state: DownloadProgress) -> None:
        if self.closing or state.work_id not in self.active_download_ids:
            return
        detail = f"：{state.detail}" if state.detail else ""
        self._set_download_status(
            state.work_id,
            f"{state.status}{detail}",
        )
        self.progress.stop()
        self.progress.configure(
            mode="determinate",
            maximum=max(state.total, 1),
            value=state.processed,
        )
        message = (
            f"下载进度 {state.processed} / {state.total}"
            f"（并发 {getattr(self, 'active_download_workers', GUI_DOWNLOAD_WORKERS_DEFAULT)}）："
            f"完成 {state.completed}，跳过 {state.skipped}，失败 {state.failed}"
        )
        if state.status == "下载中" and state.file_total:
            message += (
                f"；当前作品文件 {state.file_completed} / {state.file_total}"
            )
        self.status_var.set(message)
        self.selection_var.set(message)

    def _download_finished(self, rows: list[ManifestRow]) -> None:
        self.manifest = rows
        for row in rows:
            self._set_download_status(row.work_id, row.status)
        completed = sum(row.status.startswith("已完成") for row in rows)
        skipped = sum(row.status.startswith("已跳过") for row in rows)
        failed = sum(
            row.status.startswith(("失败", "部分失败")) for row in rows
        )
        self.active_download_ids.clear()
        summary = (
            f"下载结束：共 {len(rows)} 个，完成 {completed}，"
            f"跳过 {skipped}，失败 {failed}"
        )
        self._set_busy(False, summary)
        self.selection_var.set(summary)
        messagebox.showinfo(
            "下载完成",
            f"{summary}\n可在列表“任务状态”列查看每个作品的结果和失败原因。\n"
            "Excel 下载清单已保存到下载根目录。",
            parent=self.root,
        )

    def delete_selected(self) -> None:
        if self.busy:
            return
        source = self._source()
        selected = self._selected()
        if not selected:
            messagebox.showwarning("选择作品", "请至少选择一个作品", parent=self.root)
            return
        confirmed = messagebox.askyesno(
            "永久删除抖音原作品",
            (
                f"确定永久删除选中的 {len(selected)} 个抖音原作品吗？\n\n"
                + (
                    "当前来源是收藏夹：这会提交永久删除原作品，"
                    "不是移出收藏夹；非本人作品会由官网拒绝。\n\n"
                    if source == SOURCE_COLLECTION
                    else ""
                )
                + "删除后无法恢复，本地文件不受影响。"
            ),
            icon="warning",
            parent=self.root,
        )
        if not confirmed:
            return

        operation = f"删除 {len(selected)} 个抖音原作品"
        self.active_delete_ids = {item.id for item in selected}
        for item in selected:
            self._set_download_status(item.id, "等待删除")
        self._set_busy(True, f"正在{operation}…", cancellable=True)
        self.progress.stop()
        self.progress.configure(mode="determinate", maximum=len(selected), value=0)
        self.selection_var.set(f"删除准备中：0 / {len(selected)} 个作品")
        self._submit_cancellable(
            self.backend.delete_owner_works(
                selected,
                source=source,
                progress=lambda state: self.root.after(
                    0,
                    self._delete_progress,
                    state,
                ),
            ),
            self._delete_finished,
            operation,
        )

    def _delete_progress(self, state: DeleteProgress) -> None:
        if self.closing or state.work_id not in self.active_delete_ids:
            return
        detail = f"：{state.detail}" if state.detail else ""
        self._set_download_status(state.work_id, f"{state.status}{detail}")
        self.progress.stop()
        self.progress.configure(
            mode="determinate",
            maximum=max(state.total, 1),
            value=state.processed,
        )
        message = (
            f"删除进度 {state.processed} / {state.total}："
            f"成功 {state.deleted}，失败 {state.failed}，结果未知 {state.unknown}"
        )
        self.status_var.set(message)
        self.selection_var.set(message)

    def _delete_finished(self, results: list[DeleteResult]) -> None:
        for result in results:
            detail = f"：{result.detail}" if result.detail else ""
            self._set_download_status(result.work_id, f"{result.status}{detail}")
        deleted = sum(result.status == "已删除" for result in results)
        failed = sum(result.status == "删除失败" for result in results)
        unknown = sum(result.status == "删除结果未知" for result in results)
        self.active_delete_ids.clear()
        summary = (
            f"删除结束：共 {len(results)} 个，成功 {deleted}，"
            f"失败 {failed}，结果未知 {unknown}"
        )
        self._set_busy(False, summary)
        self.selection_var.set(f"{summary}；刷新作品可重新读取线上结果")
        messagebox.showinfo(
            "删除任务结束",
            (
                f"{summary}\n"
                "列表会保留每个作品的结果；需要核对时请点击“刷新作品”。\n"
                "本地已下载文件没有被删除。"
            ),
            parent=self.root,
        )

    def export_manifest(self) -> None:
        selected = self._selected()
        items = selected or list(self.works.values())
        if not items:
            messagebox.showwarning(
                "导出清单",
                "请先加载作品列表",
                parent=self.root,
            )
            return
        initial = f"下载清单_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="导出 Excel 下载清单",
            initialdir=self.output_var.get() or str(PROJECT_ROOT),
            initialfile=initial,
            defaultextension=".xlsx",
            filetypes=(("Excel 工作簿", "*.xlsx"),),
        )
        if not path:
            return
        try:
            source = self._source()
            collection = (
                self.collections.get(self.collection_var.get())
                if source == SOURCE_COLLECTION
                else None
            )
            rows = self.backend.manifest_from_items(
                items,
                source=source,
                collection=collection,
            )
            result = self.backend.export_last_manifest(Path(path))
        except Exception as error:
            self._error(error)
            return
        self.manifest = rows
        scope = "选中作品" if selected else "当前显示作品"
        self.status_var.set(f"已导出{scope} {len(rows)} 个：{result}")

    def choose_output(self) -> None:
        value = filedialog.askdirectory(
            parent=self.root,
            title="选择下载根目录",
            initialdir=self.output_var.get() or str(PROJECT_ROOT),
        )
        if value:
            self.output_var.set(value)

    def save_settings(self) -> None:
        if self.busy:
            return
        cookie = self.cookie_text.get("1.0", END).strip()
        self._set_busy(True, "正在保存并应用设置…")
        self.bridge.submit(
            self.backend.save_preferences(
                cookie=cookie,
                owner_url=self.owner_url_var.get(),
                output_root=self.output_var.get(),
                dynamic_cover=self.dynamic_cover_var.get(),
                static_cover=self.static_cover_var.get(),
                music=self.music_var.get(),
                original_quality=self.original_quality_var.get(),
                download_workers=normalize_download_workers(
                    self.download_workers_var.get()
                ),
                max_pages=self.max_pages_var.get(),
            ),
            self._settings_saved,
            self._error,
        )

    def _settings_saved(self, preferences: dict) -> None:
        self._set_busy(False, "设置已保存并应用")
        self._apply_preferences(preferences)
        messagebox.showinfo("设置", "设置已保存并应用", parent=self.root)

    def _append_terminal(self, text: str) -> None:
        self.terminal_output.configure(state="normal")
        self.terminal_output.insert(END, text)
        self.terminal_output.see(END)
        self.terminal_output.configure(state="disabled")

    def start_terminal(self) -> None:
        try:
            self.terminal.start()
        except Exception as error:
            self._error(error)
            return
        self.terminal_state_var.set("运行中")
        self.terminal_input.focus_set()

    def _terminal_function_changed(self, _event=None) -> None:
        selected = self.terminal_function_var.get()
        for name, hint in self.ORIGINAL_FUNCTIONS:
            if name == selected:
                self.terminal_hint_var.set(hint)
                return

    def start_selected_terminal_function(self) -> None:
        if self.terminal.process and self.terminal.process.poll() is None:
            messagebox.showinfo(
                "全部原功能",
                "已有原功能正在运行。请先完成当前提示，或点击“停止”后再启动其他功能。",
                parent=self.root,
            )
            return
        selected = self.terminal_function_var.get()
        index = next(
            (
                position
                for position, (name, _hint) in enumerate(
                    self.ORIGINAL_FUNCTIONS,
                    start=1,
                )
                if name == selected
            ),
            1,
        )
        try:
            # 5 enters the original terminal interaction mode; the second
            # command selects one of its 16 effective functions.
            self.terminal.start(["5", str(index)])
        except Exception as error:
            self._error(error)
            return
        self.terminal_state_var.set(f"运行中：{selected}")
        self._append_terminal(f"[已启动：{selected}]\n")
        self.terminal_input.focus_set()

    def send_terminal(self) -> None:
        text = self.terminal_input.get()
        if text == "":
            text = ""
        try:
            self.terminal.send(text)
        except Exception as error:
            self._error(error)
            return
        self.terminal_input.delete(0, END)

    def stop_terminal(self) -> None:
        self.terminal.stop()

    def _terminal_stopped(self) -> None:
        self.terminal_state_var.set("已停止")
        self._append_terminal("\n[原功能进程已结束]\n")

    def close(self) -> None:
        self.closing = True
        if self.active_future and not self.active_future.done():
            self.active_future.cancel()
        self.terminal.stop()

        def finish(_value=None) -> None:
            self.bridge.stop()
            self.root.destroy()

        self.bridge.submit(self.backend.close(), finish, lambda _error: finish())


def launch_gui() -> None:
    root = Tk()
    DownloaderGUI(root)
    root.mainloop()


__all__ = ["AsyncBridge", "DownloaderGUI", "TerminalSession", "launch_gui"]
