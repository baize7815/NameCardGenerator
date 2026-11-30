# -*- coding: utf-8 -*-
"""
PPT 模板批量图文生成器 Pro (NameCard & Poster Batch Generator)
- 支持任意 PPT 页面尺寸（名片、工牌、荣誉证书、商品海报、邀请函、多行长段落通知等）
- 支持 {{字段名}} 文本/多行段落、图片路径/URL 占位符、动态二维码与 vCard 电子名片码
- 支持 Microsoft PowerPoint 与 WPS 演示双引擎自动兼容 + 免安装 Excel 直接读取 .xlsx/.csv
- 内置字体缺失检测、生僻字缺字预警、单张高清实时预览、300/600 DPI 印刷级出图与 A4 裁切线拼版
"""
import os
import sys
import queue
import ctypes
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Dict, List, Optional, Any
from PIL import Image, ImageTk

from core_engine import (
    load_tabular_data,
    inspect_ppt_template,
    detect_available_ppt_engines,
    render_single_preview,
    run_batch_pipeline,
    guess_field_type,
)
from font_checker import inspect_ppt_and_data_fonts
from sample_assets import generate_all_samples


def enable_windows_high_dpi():
    """开启 Windows 高分屏 DPI 感知，解决 125%/150%/200% 缩放下 Tkinter 字体发虚问题"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


TYPE_DISPLAY_TO_CODE = {
    "文本 / 多行段落": "text",
    "图片 (路径/网址)": "image",
    "二维码 (链接/文本)": "qrcode",
    "电子名片二维码 (vCard)": "vcard",
}
TYPE_CODE_TO_DISPLAY = {v: k for k, v in TYPE_DISPLAY_TO_CODE.items()}

FIT_DISPLAY_TO_CODE = {
    "居中裁切铺满 (不变形·推荐)": "cover",
    "完整显示留白 (Contain)": "contain",
    "拉伸填满占位框 (Stretch)": "stretch",
}

DPI_OPTIONS = {
    "300 DPI (标准印刷级 · 推荐)": 300,
    "600 DPI (超清印刷级)": 600,
    "150 DPI (高清屏幕 / 微信转发)": 150,
    "96 DPI (普通网页尺寸)": 96,
}

ENGINE_OPTIONS = {
    "自动选择 (优先 PowerPoint，其次 WPS)": "auto",
    "Microsoft PowerPoint": "microsoft",
    "WPS 演示 (WPS Office)": "wps",
    "仅生成 PPTX (免安装 Office/WPS)": "pptx_only",
}


class NameCardGeneratorApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("PPT 模板批量图文生成器 Pro — 名片 / 海报 / 工牌 / 证书")
        self.root.geometry("1180x780")
        self.root.minsize(1020, 680)
        self.root.configure(bg="#F1F5F9")

        # 内部状态数据
        self.template_info: Optional[Dict[str, Any]] = None
        self.excel_data: Optional[Dict[str, Any]] = None
        self.mapping_rows_ui: List[Dict[str, Any]] = []
        self.legacy_col_combos: List[ttk.Combobox] = []

        self.preview_pil_img: Optional[Image.Image] = None
        self.preview_tk_img: Optional[ImageTk.PhotoImage] = None
        self.preview_row_idx: int = 0

        self.worker_thread: Optional[threading.Thread] = None
        self.cancel_event = threading.Event()
        self.msg_queue: "queue.Queue[Dict[str, Any]]" = queue.Queue()

        self._setup_styles()
        self._build_ui()
        self._check_local_engines_on_startup()
        self.root.after(80, self._poll_queue)

    def _setup_styles(self):
        style = ttk.Style(self.root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")

        default_font = ("Microsoft YaHei UI", 9)
        bold_font = ("Microsoft YaHei UI", 9, "bold")
        title_font = ("Microsoft YaHei UI", 13, "bold")

        style.configure(".", font=default_font)
        style.configure("Card.TFrame", background="#FFFFFF")
        style.configure("AppBg.TFrame", background="#F1F5F9")
        style.configure("CardTitle.TLabel", background="#FFFFFF", foreground="#0F172A", font=bold_font)
        style.configure("CardText.TLabel", background="#FFFFFF", foreground="#334155", font=default_font)
        style.configure("Muted.TLabel", background="#FFFFFF", foreground="#64748B", font=("Microsoft YaHei UI", 8))
        style.configure("Badge.TLabel", background="#EFF6FF", foreground="#1D4ED8", font=("Microsoft YaHei UI", 8))
        style.configure("HeaderTitle.TLabel", background="#1E293B", foreground="#FFFFFF", font=title_font)
        style.configure("HeaderSub.TLabel", background="#1E293B", foreground="#94A3B8", font=("Microsoft YaHei UI", 9))
        style.configure("Card.TRadiobutton", background="#FFFFFF", foreground="#1E293B")
        style.configure("Card.TCheckbutton", background="#FFFFFF", foreground="#1E293B")

    def _build_ui(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        # ==================== 顶部深色标题栏 ====================
        header = tk.Frame(self.root, bg="#1E293B", padx=18, pady=10)
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(0, weight=1)

        title_box = tk.Frame(header, bg="#1E293B")
        title_box.grid(row=0, column=0, sticky="w")
        ttk.Label(title_box, text="PPT 模板批量图文生成器 Pro", style="HeaderTitle.TLabel").pack(anchor="w")
        ttk.Label(
            title_box,
            text="支持 {{字段}} 文本与多行长段落 · 表格图片路径自动裁剪填充 · 动态二维码/电子名片 · 300/600 DPI 印刷出图",
            style="HeaderSub.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        btn_sample = tk.Button(
            header,
            text="✨ 一键生成并加载示例模板",
            font=("Microsoft YaHei UI", 9, "bold"),
            bg="#3B82F6",
            fg="#FFFFFF",
            activebackground="#2563EB",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self._on_generate_samples,
        )
        btn_sample.grid(row=0, column=1, sticky="e")

        # ==================== 主体双栏工作台 ====================
        body = ttk.Frame(self.root, style="AppBg.TFrame", padding=(12, 10, 12, 10))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=56)
        body.columnconfigure(1, weight=44)
        body.rowconfigure(0, weight=1)

        # -------------------- 左栏：配置区 --------------------
        left_col = ttk.Frame(body, style="AppBg.TFrame")
        left_col.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_col.columnconfigure(0, weight=1)
        left_col.rowconfigure(1, weight=1)

        self._build_file_section(left_col)
        self._build_mapping_section(left_col)
        self._build_export_section(left_col)

        # -------------------- 右栏：实时预览与预检日志 --------------------
        right_col = ttk.Frame(body, style="AppBg.TFrame")
        right_col.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_col.columnconfigure(0, weight=1)
        right_col.rowconfigure(0, weight=58)
        right_col.rowconfigure(1, weight=42)

        self._build_preview_section(right_col)
        self._build_action_and_log_section(right_col)

    def _make_card(self, parent, row: int, pady=(0, 8), sticky="ew") -> tk.Frame:
        outer = tk.Frame(parent, bg="#CBD5E1", bd=0, padx=1, pady=1)
        outer.grid(row=row, column=0, sticky=sticky, pady=pady)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(0, weight=1)
        inner = tk.Frame(outer, bg="#FFFFFF", padx=12, pady=10)
        inner.grid(row=0, column=0, sticky="nsew")
        inner.columnconfigure(0, weight=1)
        return inner

    # -------------------- 1. 文件选择卡片 --------------------
    def _build_file_section(self, parent):
        card = self._make_card(parent, row=0)
        ttk.Label(card, text="① 选择 PPT 模板与表格名单", style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 6)
        )

        card.columnconfigure(1, weight=1)

        # PPT 模板行
        ttk.Label(card, text="PPT 模板：", style="CardText.TLabel").grid(row=1, column=0, sticky="w", pady=3)
        self.ppt_path_var = tk.StringVar()
        ttk.Entry(card, textvariable=self.ppt_path_var).grid(row=1, column=1, columnspan=2, sticky="ew", padx=5, pady=3)
        ttk.Button(card, text="浏览...", width=9, command=self.browse_ppt).grid(row=1, column=3, pady=3)

        self.ppt_info_var = tk.StringVar(value="支持任意尺寸 .pptx 模板（在文本框或矩形中写 {{字段名}} 即可作为文字/段落或图片占位符）")
        ttk.Label(card, textvariable=self.ppt_info_var, style="Muted.TLabel").grid(
            row=2, column=1, columnspan=3, sticky="w", padx=5, pady=(0, 4)
        )

        # Excel / CSV 文件行
        ttk.Label(card, text="名单表格：", style="CardText.TLabel").grid(row=3, column=0, sticky="w", pady=3)
        self.excel_path_var = tk.StringVar()
        ttk.Entry(card, textvariable=self.excel_path_var).grid(row=3, column=1, sticky="ew", padx=5, pady=3)

        sheet_box = tk.Frame(card, bg="#FFFFFF")
        sheet_box.grid(row=3, column=2, sticky="e", padx=2)
        ttk.Label(sheet_box, text="表：", style="CardText.TLabel").pack(side="left")
        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(sheet_box, textvariable=self.sheet_var, state="readonly", width=11)
        self.sheet_combo.pack(side="left")
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda _e: self._reload_excel(keep_sheet=True))

        ttk.Button(card, text="浏览...", width=9, command=self.browse_excel).grid(row=3, column=3, pady=3)

        self.excel_info_var = tk.StringVar(value="支持 .xlsx / .csv / .tsv（免安装 Excel 直接读取，单元格内换行自动保留为多段落）")
        ttk.Label(card, textvariable=self.excel_info_var, style="Muted.TLabel").grid(
            row=4, column=1, columnspan=3, sticky="w", padx=5
        )

    # -------------------- 2. 字段映射卡片 --------------------
    def _build_mapping_section(self, parent):
        card = self._make_card(parent, row=1, sticky="nsew")
        card.rowconfigure(2, weight=1)

        top_row = tk.Frame(card, bg="#FFFFFF")
        top_row.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        top_row.columnconfigure(0, weight=1)

        ttk.Label(top_row, text="② 占位符与数据列映射（文字 / 多行段落 / 图片 / 二维码）", style="CardTitle.TLabel").grid(
            row=0, column=0, sticky="w"
        )

        fit_frame = tk.Frame(top_row, bg="#FFFFFF")
        fit_frame.grid(row=0, column=1, sticky="e")
        ttk.Label(fit_frame, text="图片填充：", style="Muted.TLabel").pack(side="left")
        self.img_fit_var = tk.StringVar(value=list(FIT_DISPLAY_TO_CODE.keys())[0])
        ttk.Combobox(
            fit_frame, textvariable=self.img_fit_var, values=list(FIT_DISPLAY_TO_CODE.keys()), state="readonly", width=21
        ).pack(side="left")

        # 模式单选栏
        mode_bar = tk.Frame(card, bg="#FFFFFF")
        mode_bar.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        self.mode_var = tk.StringVar(value="placeholder")
        ttk.Radiobutton(
            mode_bar,
            text="智能 {{占位符}} 映射模式 (推荐，不限字段数)",
            variable=self.mode_var,
            value="placeholder",
            style="Card.TRadiobutton",
            command=self._refresh_mapping_table,
        ).pack(side="left", padx=(0, 14))
        ttk.Radiobutton(
            mode_bar,
            text="兼容旧版：按文本框图层顺序填充",
            variable=self.mode_var,
            value="legacy",
            style="Card.TRadiobutton",
            command=self._refresh_mapping_table,
        ).pack(side="left")

        # 可滚动映射表区域
        table_border = tk.Frame(card, bg="#E2E8F0", padx=1, pady=1)
        table_border.grid(row=2, column=0, sticky="nsew")
        table_border.columnconfigure(0, weight=1)
        table_border.rowconfigure(0, weight=1)

        self.map_canvas = tk.Canvas(table_border, bg="#F8FAFC", highlightthickness=0, height=165)
        self.map_scroll = ttk.Scrollbar(table_border, orient="vertical", command=self.map_canvas.yview)
        self.map_inner = tk.Frame(self.map_canvas, bg="#F8FAFC", padx=8, pady=6)

        self.map_inner_win = self.map_canvas.create_window((0, 0), window=self.map_inner, anchor="nw")
        self.map_canvas.configure(yscrollcommand=self.map_scroll.set)

        self.map_canvas.grid(row=0, column=0, sticky="nsew")
        self.map_scroll.grid(row=0, column=1, sticky="ns")

        self.map_inner.bind("<Configure>", lambda _e: self.map_canvas.configure(scrollregion=self.map_canvas.bbox("all")))
        self.map_canvas.bind("<Configure>", lambda e: self.map_canvas.itemconfigure(self.map_inner_win, width=e.width))
        self.map_canvas.bind("<Enter>", lambda _e: self.map_canvas.bind_all("<MouseWheel>", self._on_map_mousewheel))
        self.map_canvas.bind("<Leave>", lambda _e: self.map_canvas.unbind_all("<MouseWheel>"))

        self._refresh_mapping_table()

    def _on_map_mousewheel(self, event):
        self.map_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    # -------------------- 3. 导出与分辨率设置卡片 --------------------
    def _build_export_section(self, parent):
        card = self._make_card(parent, row=2, pady=(0, 0))
        ttk.Label(card, text="③ 渲染分辨率、WPS/Office 兼容与输出格式", style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 6)
        )
        card.columnconfigure(1, weight=1)
        card.columnconfigure(3, weight=1)

        # 引擎与 DPI
        ttk.Label(card, text="渲染引擎：", style="CardText.TLabel").grid(row=1, column=0, sticky="w", pady=3)
        self.engine_var = tk.StringVar(value=list(ENGINE_OPTIONS.keys())[0])
        engine_cb = ttk.Combobox(
            card, textvariable=self.engine_var, values=list(ENGINE_OPTIONS.keys()), state="readonly"
        )
        engine_cb.grid(row=1, column=1, sticky="ew", padx=(4, 10), pady=3)

        ttk.Label(card, text="输出清晰度：", style="CardText.TLabel").grid(row=1, column=2, sticky="w", pady=3)
        self.dpi_var = tk.StringVar(value=list(DPI_OPTIONS.keys())[0])
        dpi_cb = ttk.Combobox(card, textvariable=self.dpi_var, values=list(DPI_OPTIONS.keys()), state="readonly")
        dpi_cb.grid(row=1, column=3, sticky="ew", padx=(4, 0), pady=3)
        dpi_cb.bind("<<ComboboxSelected>>", lambda _e: self._update_pixel_estimate())

        self.px_est_var = tk.StringVar(value="选择模板后将自动计算精确输出像素尺寸")
        ttk.Label(card, textvariable=self.px_est_var, style="Badge.TLabel").grid(
            row=2, column=0, columnspan=4, sticky="w", pady=(2, 5), ipadx=6, ipady=1
        )

        # 导出格式多选
        fmt_row = tk.Frame(card, bg="#FFFFFF")
        fmt_row.grid(row=3, column=0, columnspan=4, sticky="w", pady=3)
        ttk.Label(fmt_row, text="导出格式：", style="CardText.TLabel").pack(side="left")

        self.exp_png_var = tk.BooleanVar(value=True)
        self.exp_jpg_var = tk.BooleanVar(value=False)
        self.exp_pptx_var = tk.BooleanVar(value=True)
        self.exp_pdf_var = tk.BooleanVar(value=False)
        self.exp_a4_var = tk.BooleanVar(value=False)

        ttk.Checkbutton(fmt_row, text="高清 PNG", variable=self.exp_png_var, style="Card.TCheckbutton").pack(side="left", padx=6)
        ttk.Checkbutton(fmt_row, text="高清 JPG", variable=self.exp_jpg_var, style="Card.TCheckbutton").pack(side="left", padx=6)
        ttk.Checkbutton(fmt_row, text="合并 PPTX", variable=self.exp_pptx_var, style="Card.TCheckbutton").pack(side="left", padx=6)
        ttk.Checkbutton(fmt_row, text="印刷级矢量 PDF", variable=self.exp_pdf_var, style="Card.TCheckbutton").pack(side="left", padx=6)
        ttk.Checkbutton(fmt_row, text="A4 拼版打印页(含裁切线)", variable=self.exp_a4_var, style="Card.TCheckbutton").pack(side="left", padx=6)

        # 文件命名规则
        name_row = tk.Frame(card, bg="#FFFFFF")
        name_row.grid(row=4, column=0, columnspan=4, sticky="ew", pady=3)
        name_row.columnconfigure(1, weight=1)
        ttk.Label(name_row, text="文件命名：", style="CardText.TLabel").grid(row=0, column=0, sticky="w")
        self.filename_pat_var = tk.StringVar(value="{序号}_{{姓名}}")
        ttk.Entry(name_row, textvariable=self.filename_pat_var).grid(row=0, column=1, sticky="ew", padx=5)
        ttk.Label(name_row, text="支持 {序号} 与任意 {{列名}}", style="Muted.TLabel").grid(row=0, column=2, sticky="e")

        # 输出目录
        out_row = tk.Frame(card, bg="#FFFFFF")
        out_row.grid(row=5, column=0, columnspan=4, sticky="ew", pady=3)
        out_row.columnconfigure(1, weight=1)
        ttk.Label(out_row, text="输出目录：", style="CardText.TLabel").grid(row=0, column=0, sticky="w")
        self.out_dir_var = tk.StringVar()
        ttk.Entry(out_row, textvariable=self.out_dir_var).grid(row=0, column=1, sticky="ew", padx=5)
        ttk.Button(out_row, text="选择...", width=8, command=self.browse_out_dir).grid(row=0, column=2, padx=(0, 4))
        ttk.Button(out_row, text="打开目录", width=9, command=self.open_out_dir).grid(row=0, column=3)

        # 排版细节辅助选项
        opt_row = tk.Frame(card, bg="#FFFFFF")
        opt_row.grid(row=6, column=0, columnspan=4, sticky="w", pady=(4, 0))
        self.auto_shrink_var = tk.BooleanVar(value=True)
        self.pad_name_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            opt_row, text="超长段落溢出时自动微缩字号防爆框", variable=self.auto_shrink_var, style="Card.TCheckbutton"
        ).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(
            opt_row, text="两字姓名中间自动加全角空格对齐 (如：张　三)", variable=self.pad_name_var, style="Card.TCheckbutton"
        ).pack(side="left")

    # -------------------- 4. 右上：高清实时预览卡片 --------------------
    def _build_preview_section(self, parent):
        card = self._make_card(parent, row=0, pady=(0, 8), sticky="nsew")
        card.rowconfigure(1, weight=1)

        bar = tk.Frame(card, bg="#FFFFFF")
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        bar.columnconfigure(0, weight=1)

        ttk.Label(bar, text="👁 单张效果实时预览", style="CardTitle.TLabel").grid(row=0, column=0, sticky="w")

        nav = tk.Frame(bar, bg="#FFFFFF")
        nav.grid(row=0, column=1, sticky="e")
        ttk.Button(nav, text="◀ 上一条", width=8, command=lambda: self._step_preview(-1)).pack(side="left", padx=2)
        self.prev_idx_label = ttk.Label(nav, text="第 0/0 条", style="CardText.TLabel", width=10, anchor="center")
        self.prev_idx_label.pack(side="left", padx=4)
        ttk.Button(nav, text="下一条 ▶", width=8, command=lambda: self._step_preview(1)).pack(side="left", padx=2)

        self.btn_preview = tk.Button(
            nav,
            text="渲染预览",
            font=("Microsoft YaHei UI", 9, "bold"),
            bg="#0F766E",
            fg="#FFFFFF",
            activebackground="#115E59",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=10,
            pady=2,
            cursor="hand2",
            command=self.trigger_preview,
        )
        self.btn_preview.pack(side="left", padx=(6, 0))

        self.preview_canvas = tk.Canvas(card, bg="#E2E8F0", highlightthickness=1, highlightbackground="#CBD5E1")
        self.preview_canvas.grid(row=1, column=0, sticky="nsew")
        self.preview_canvas.bind("<Configure>", lambda _e: self._redraw_preview_canvas())

        self.preview_caption_var = tk.StringVar(value="选好模板与表格后，点击“渲染预览”可在批量出图前确认字体、照片裁切与排版效果")
        ttk.Label(card, textvariable=self.preview_caption_var, style="Muted.TLabel").grid(
            row=2, column=0, sticky="w", pady=(5, 0)
        )

    # -------------------- 5. 右下：字体预检、操作按钮与运行日志 --------------------
    def _build_action_and_log_section(self, parent):
        card = self._make_card(parent, row=1, pady=(0, 0), sticky="nsew")
        card.rowconfigure(3, weight=1)

        btn_bar = tk.Frame(card, bg="#FFFFFF")
        btn_bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        btn_bar.columnconfigure(1, weight=1)

        self.btn_font_check = tk.Button(
            btn_bar,
            text="🔍 字体与生僻字预检",
            font=("Microsoft YaHei UI", 9),
            bg="#F1F5F9",
            fg="#1E293B",
            activebackground="#E2E8F0",
            relief="groove",
            padx=10,
            pady=6,
            cursor="hand2",
            command=self.run_font_preflight,
        )
        self.btn_font_check.grid(row=0, column=0, padx=(0, 8))

        self.btn_start = tk.Button(
            btn_bar,
            text="🚀 开始批量生成",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg="#1D4ED8",
            fg="#FFFFFF",
            activebackground="#1E40AF",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=16,
            pady=6,
            cursor="hand2",
            command=self.start_batch_generation,
        )
        self.btn_start.grid(row=0, column=1, sticky="ew", padx=(0, 8))

        self.btn_stop = tk.Button(
            btn_bar,
            text="⏹ 停止",
            font=("Microsoft YaHei UI", 9),
            bg="#FEE2E2",
            fg="#991B1B",
            activebackground="#FECACA",
            relief="flat",
            padx=12,
            pady=6,
            state="disabled",
            command=self.stop_worker,
        )
        self.btn_stop.grid(row=0, column=2)

        # 进度条与状态行
        self.progress = ttk.Progressbar(card, mode="determinate", maximum=100)
        self.progress.grid(row=1, column=0, sticky="ew", pady=(2, 3))

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(card, textvariable=self.status_var, style="CardText.TLabel").grid(row=2, column=0, sticky="w", pady=(0, 4))

        # 日志文本框
        log_frame = tk.Frame(card, bg="#CBD5E1", padx=1, pady=1)
        log_frame.grid(row=3, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        self.log_text = tk.Text(
            log_frame,
            height=7,
            bg="#0F172A",
            fg="#E2E8F0",
            font=("Consolas", 9),
            relief="flat",
            padx=8,
            pady=6,
            wrap="word",
        )
        log_scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        log_scroll.grid(row=0, column=1, sticky="ns")

        self.log_text.tag_configure("ok", foreground="#4ADE80")
        self.log_text.tag_configure("warn", foreground="#FBBF24")
        self.log_text.tag_configure("err", foreground="#F87171")
        self.log_text.tag_configure("info", foreground="#93C5FD")

    # ==========================================================================
    # 交互事件与数据联动逻辑
    # ==========================================================================

    def log(self, msg: str, level: str = "normal"):
        self.log_text.configure(state="normal")
        tag = level if level in ("ok", "warn", "err", "info") else ()
        self.log_text.insert("end", msg + "\n", tag)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _check_local_engines_on_startup(self):
        engines = detect_available_ppt_engines()
        if engines:
            names = "、".join(e["label"] for e in engines)
            self.log(f"[环境就绪] 已检测到可用高清渲染引擎：{names}（绝不强杀您正在编辑的其他文档）", "ok")
        else:
            self.log("[提示] 未检测到安装 PowerPoint 或 WPS 演示，默认可使用“仅生成 PPTX”免 Office 模式。", "warn")

    def _on_generate_samples(self):
        target_dir = filedialog.askdirectory(
            title="选择保存示例模板与示例数据的文件夹",
            initialdir=os.getcwd(),
        )
        if not target_dir:
            return
        try:
            paths = generate_all_samples(target_dir)
            self.log(f"[示例已生成] 目录：{target_dir}", "ok")
            self.log("  1) 示例模板_带照片与简介海报.pptx（演示 {{照片}} 图片框 + {{个人简介}} 多行段落 + 二维码）", "info")
            self.log("  2) 示例模板_商务名片.pptx（标准 90×54mm 名片模板）", "info")
            self.log("  3) example.xlsx + 示例头像/（标准真 Excel 数据与配套人物照片）", "info")

            use_poster = messagebox.askyesno(
                "示例生成成功",
                f"全套示例文件已生成到：\n{target_dir}\n\n"
                "是否立即加载【带照片与多行段落的海报/工牌模板】进行体验？\n"
                "（点“否”则加载【商务名片模板】）",
            )
            chosen_tpl = paths["poster_template"] if use_poster else paths["card_template"]
            self.ppt_path_var.set(chosen_tpl)
            self._reload_ppt_template()
            self.excel_path_var.set(paths["excel"])
            self._reload_excel(keep_sheet=False)
        except Exception as e:
            messagebox.showerror("生成示例失败", str(e))

    def browse_ppt(self):
        fn = filedialog.askopenfilename(
            title="选择 PPT 模板文件 (.pptx)",
            filetypes=[("PowerPoint 模板", "*.pptx"), ("所有文件", "*.*")],
        )
        if fn:
            self.ppt_path_var.set(fn)
            self._reload_ppt_template()

    def browse_excel(self):
        fn = filedialog.askopenfilename(
            title="选择名单数据文件 (.xlsx / .csv / .tsv)",
            filetypes=[
                ("表格数据文件", "*.xlsx *.xlsm *.csv *.tsv *.txt"),
                ("Excel 文件", "*.xlsx *.xlsm"),
                ("CSV / 文本表格", "*.csv *.tsv *.txt"),
                ("所有文件", "*.*"),
            ],
        )
        if fn:
            self.excel_path_var.set(fn)
            self._reload_excel(keep_sheet=False)

    def browse_out_dir(self):
        d = filedialog.askdirectory(title="选择导出文件保存目录")
        if d:
            self.out_dir_var.set(d)

    def open_out_dir(self):
        d = self.out_dir_var.get().strip()
        if not d:
            messagebox.showinfo("提示", "请先设置输出目录")
            return
        os.makedirs(d, exist_ok=True)
        os.startfile(os.path.abspath(d))

    def _reload_ppt_template(self):
        path = self.ppt_path_var.get().strip()
        if not path or not os.path.exists(path):
            return
        try:
            self.template_info = inspect_ppt_template(path)
            w_mm = self.template_info["width_mm"]
            h_mm = self.template_info["height_mm"]
            phs = self.template_info["placeholders"]

            if phs:
                self.mode_var.set("placeholder")
                names_preview = "、".join(f"{{{{{p['name']}}}}}" for p in phs[:6])
                if len(phs) > 6:
                    names_preview += f" 等 {len(phs)} 个"
                self.ppt_info_var.set(f"页面尺寸：{w_mm} × {h_mm} mm  |  识别到 {len(phs)} 个占位符：{names_preview}")
            else:
                self.mode_var.set("legacy")
                cnt = self.template_info["legacy_text_shape_count"]
                self.ppt_info_var.set(
                    f"页面尺寸：{w_mm} × {h_mm} mm  |  未检测到 {{{{占位符}}}}，已自动切换为旧版顺序模式（共 {cnt} 个文本框）"
                )

            if not self.out_dir_var.get().strip():
                tpl_stem = os.path.splitext(os.path.basename(path))[0]
                self.out_dir_var.set(os.path.join(os.path.dirname(os.path.abspath(path)), f"{tpl_stem}_批量出图"))

            self._update_pixel_estimate()
            self._refresh_mapping_table()
            self.log(f"[模板已加载] {os.path.basename(path)} ({w_mm}×{h_mm}mm，{len(phs)} 个占位符)", "info")
        except Exception as e:
            messagebox.showerror("读取 PPT 模板出错", str(e))

    def _reload_excel(self, keep_sheet: bool = False):
        path = self.excel_path_var.get().strip()
        if not path or not os.path.exists(path):
            return
        try:
            req_sheet = self.sheet_var.get() if keep_sheet else None
            self.excel_data = load_tabular_data(path, sheet_name=req_sheet)
            sheets = self.excel_data["sheets"]
            self.sheet_combo["values"] = sheets
            self.sheet_var.set(self.excel_data["active_sheet"])

            rows = self.excel_data["rows"]
            headers = self.excel_data["headers"]
            self.excel_info_var.set(
                f"已读取 {len(rows)} 条有效记录  |  共 {len(headers)} 列：{', '.join(headers[:7])}{'...' if len(headers) > 7 else ''}"
            )
            if self.excel_data.get("warning"):
                self.log(f"[兼容提示] {self.excel_data['warning']}", "warn")

            # 智能设置默认文件名模板
            if self.filename_pat_var.get().strip() == "{序号}_{{姓名}}" and headers and "姓名" not in headers:
                self.filename_pat_var.set(f"{{序号}}_{{{{{headers[0]}}}}}")

            self.preview_row_idx = 0
            self._update_preview_nav_label()
            self._refresh_mapping_table()
            self.log(f"[数据已加载] {os.path.basename(path)} [{self.excel_data['active_sheet']}]：{len(rows)} 行数据", "info")
        except Exception as e:
            messagebox.showerror("读取表格数据出错", str(e))

    def _update_pixel_estimate(self):
        if not self.template_info:
            self.px_est_var.set("选择模板后将自动计算精确输出像素尺寸")
            return
        dpi = DPI_OPTIONS.get(self.dpi_var.get(), 300)
        w_mm = self.template_info["width_mm"]
        h_mm = self.template_info["height_mm"]
        px_w = round((w_mm / 25.4) * dpi)
        px_h = round((h_mm / 25.4) * dpi)
        self.px_est_var.set(f"📐 物理尺寸 {w_mm} × {h_mm} mm  →  在 {dpi} DPI 下输出单张精确像素：{px_w} × {px_h} px")

    def _update_preview_nav_label(self):
        tot = len(self.excel_data["rows"]) if self.excel_data else 0
        cur = (self.preview_row_idx + 1) if tot > 0 else 0
        self.prev_idx_label.configure(text=f"第 {cur}/{tot} 条")

    def _refresh_mapping_table(self):
        for w in self.map_inner.winfo_children():
            w.destroy()
        self.mapping_rows_ui.clear()
        self.legacy_col_combos.clear()

        headers = self.excel_data["headers"] if self.excel_data else []
        rows_sample = self.excel_data["rows"] if self.excel_data else []
        col_choices = ["(不填充 / 留空)"] + headers

        if self.mode_var.get() == "legacy":
            count = self.template_info["legacy_text_shape_count"] if self.template_info else 4
            count = max(1, min(count, 20))
            tk.Label(
                self.map_inner,
                text="旧版顺序模式：将按 PPT 第 1 页非空文本框从底到顶的顺序依次填入所选列（已修复背景框错位与倒序 Bug）",
                bg="#F8FAFC",
                fg="#475569",
                font=("Microsoft YaHei UI", 8),
            ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))

            for idx in range(count):
                tk.Label(
                    self.map_inner, text=f"第 {idx + 1} 个文本框：", bg="#F8FAFC", fg="#1E293B"
                ).grid(row=idx + 1, column=0, sticky="w", padx=4, pady=3)
                default_col = headers[idx] if idx < len(headers) else "(不填充 / 留空)"
                cb = ttk.Combobox(self.map_inner, values=col_choices, state="readonly", width=28)
                cb.set(default_col)
                cb.grid(row=idx + 1, column=1, sticky="ew", padx=6, pady=3)
                self.legacy_col_combos.append(cb)
            self.map_inner.columnconfigure(1, weight=1)
            return

        # 占位符映射模式
        phs = self.template_info["placeholders"] if self.template_info else []
        if not phs:
            tk.Label(
                self.map_inner,
                text="请先选择含 {{占位符}} 的 PPT 模板（或点击右上角“✨ 一键生成并加载示例模板”立即体验）\n\n"
                     "💡 模板制作超简单：\n"
                     "  • 文字或长段落：在任意文本框写 {{姓名}}、{{个人简介}} 等\n"
                     "  • 插入动态图片：画一个矩形/圆角矩形/圆形摆好位置，直接在里面写 {{照片}} 或 {{产品图}}\n"
                     "  • 插入二维码：画一个正方形框，在里面写 {{二维码}}",
                bg="#F8FAFC",
                fg="#475569",
                justify="left",
                font=("Microsoft YaHei UI", 8),
            ).grid(row=0, column=0, sticky="w", padx=4, pady=4)
            return

        # 表头
        tk.Label(self.map_inner, text="PPT 占位符", bg="#F8FAFC", fg="#64748B", font=("Microsoft YaHei UI", 8, "bold")).grid(
            row=0, column=0, sticky="w", padx=4, pady=(0, 4)
        )
        tk.Label(self.map_inner, text="填充内容类型", bg="#F8FAFC", fg="#64748B", font=("Microsoft YaHei UI", 8, "bold")).grid(
            row=0, column=1, sticky="w", padx=6, pady=(0, 4)
        )
        tk.Label(self.map_inner, text="绑定表格数据列", bg="#F8FAFC", fg="#64748B", font=("Microsoft YaHei UI", 8, "bold")).grid(
            row=0, column=2, sticky="w", padx=4, pady=(0, 4)
        )
        self.map_inner.columnconfigure(2, weight=1)

        for r_idx, ph in enumerate(phs, start=1):
            pname = ph["name"]
            matched_col = "(不填充 / 留空)"
            for h in headers:
                if h.strip().lower() == pname.strip().lower():
                    matched_col = h
                    break
            if matched_col == "(不填充 / 留空)":
                for h in headers:
                    if pname.strip().lower() in h.strip().lower() or h.strip().lower() in pname.strip().lower():
                        matched_col = h
                        break

            # 结合样本列数据进一步精准判断是否是图片列或电子名片码
            col_samples = [r.get(matched_col, "") for r in rows_sample[:8]] if matched_col in headers else []
            stype = ph["suggested_type"]
            if stype == "text" and col_samples:
                stype = guess_field_type(pname, is_picture_shape=False, sample_values=col_samples)
            if stype == "qrcode" and matched_col == "(不填充 / 留空)" and any(k in headers for k in ("姓名", "电话", "手机")):
                stype = "vcard"

            lbl = tk.Label(
                self.map_inner,
                text=f"{{{{{pname}}}}}",
                bg="#EFF6FF",
                fg="#1E40AF",
                font=("Consolas", 9, "bold"),
                padx=6,
                pady=2,
            )
            lbl.grid(row=r_idx, column=0, sticky="w", padx=4, pady=3)

            type_var = tk.StringVar(value=TYPE_CODE_TO_DISPLAY.get(stype, "文本 / 多行段落"))
            type_cb = ttk.Combobox(
                self.map_inner,
                textvariable=type_var,
                values=list(TYPE_DISPLAY_TO_CODE.keys()),
                state="readonly",
                width=19,
            )
            type_cb.grid(row=r_idx, column=1, sticky="w", padx=6, pady=3)

            col_var = tk.StringVar(value=matched_col)
            col_cb = ttk.Combobox(
                self.map_inner,
                textvariable=col_var,
                values=col_choices,
                state="readonly",
                width=22,
            )
            col_cb.grid(row=r_idx, column=2, sticky="ew", padx=4, pady=3)

            self.mapping_rows_ui.append({"name": pname, "type_var": type_var, "col_var": col_var})

    def _collect_field_configs(self) -> Dict[str, Dict[str, str]]:
        cfgs = {}
        for item in self.mapping_rows_ui:
            tcode = TYPE_DISPLAY_TO_CODE.get(item["type_var"].get(), "text")
            cval = item["col_var"].get()
            col_name = "" if cval == "(不填充 / 留空)" else cval
            cfgs[item["name"]] = {"type": tcode, "column": col_name}
        return cfgs

    def _collect_legacy_columns(self) -> List[str]:
        cols = []
        for cb in self.legacy_col_combos:
            v = cb.get()
            cols.append("" if v == "(不填充 / 留空)" else v)
        return cols

    def _get_search_dirs(self) -> List[str]:
        dirs = []
        if self.excel_path_var.get().strip():
            dirs.append(os.path.dirname(os.path.abspath(self.excel_path_var.get().strip())))
        if self.ppt_path_var.get().strip():
            d2 = os.path.dirname(os.path.abspath(self.ppt_path_var.get().strip()))
            if d2 not in dirs:
                dirs.append(d2)
        return dirs

    # ==========================================================================
    # 字体预检、单张实时预览与后台批量执行
    # ==========================================================================

    def run_font_preflight(self) -> bool:
        ppt_path = self.ppt_path_var.get().strip()
        if not ppt_path or not os.path.exists(ppt_path):
            messagebox.showwarning("提示", "请先选择有效的 PPT 模板文件")
            return False

        rows = self.excel_data["rows"] if self.excel_data else None
        self.status_var.set("正在扫描模板字体与生僻字覆盖情况...")
        self.root.update_idletasks()

        try:
            report = inspect_ppt_and_data_fonts(ppt_path, rows)
            self.log("─── 字体与生僻字预检报告 ───", "info")
            for f in report["used_fonts"]:
                lvl = "ok" if f["status"] == "installed" else ("warn" if f["status"] == "embedded" else "err")
                icon = "✓" if f["status"] == "installed" else ("!" if f["status"] == "embedded" else "✗")
                self.log(f"  [{icon}] 字体 [{f['name']}]：{f['detail']}", lvl)

            if report["rare_char_warnings"]:
                for w in report["rare_char_warnings"][:10]:
                    self.log(
                        f"  [缺字预警] 第 {w['row']} 行 [{w['column']}] 字符 '{w['char']}' ({w['codepoint']}) 在字体 [{w['font']}] 中缺失，可能变方框或宋体！",
                        "warn",
                    )
                if len(report["rare_char_warnings"]) > 10:
                    self.log(f"  ... 另有 {len(report['rare_char_warnings']) - 10} 处生僻字缺字预警", "warn")
            elif rows:
                self.log("  [✓] 生僻字检测通过：名单内全部汉字均被模板字体完整覆盖！", "ok")

            self.status_var.set("字体预检完成")
            return len(report["missing_fonts"]) == 0
        except Exception as e:
            self.log(f"[预检异常] {e}", "err")
            self.status_var.set("就绪")
            return True

    def _step_preview(self, delta: int):
        if not self.excel_data or not self.excel_data["rows"]:
            return
        tot = len(self.excel_data["rows"])
        self.preview_row_idx = (self.preview_row_idx + delta) % tot
        self._update_preview_nav_label()
        self.trigger_preview()

    def trigger_preview(self):
        if self.worker_thread and self.worker_thread.is_alive():
            return
        ppt_path = self.ppt_path_var.get().strip()
        if not ppt_path or not os.path.exists(ppt_path):
            messagebox.showwarning("提示", "请先选择 PPT 模板文件")
            return
        if not self.excel_data or not self.excel_data["rows"]:
            messagebox.showwarning("提示", "请先选择包含有效数据的名单表格文件")
            return

        engine_code = ENGINE_OPTIONS.get(self.engine_var.get(), "auto")
        if engine_code == "pptx_only":
            messagebox.showinfo("提示", "当前选择了“仅生成 PPTX (免安装 Office)”模式，图像光栅化预览需要 PowerPoint 或 WPS 演示支持。")
            return

        row_data = self.excel_data["rows"][self.preview_row_idx]
        mode = self.mode_var.get()
        field_cfgs = self._collect_field_configs()
        legacy_cols = self._collect_legacy_columns()
        search_dirs = self._get_search_dirs()
        fit_mode = FIT_DISPLAY_TO_CODE.get(self.img_fit_var.get(), "cover")
        pad_name = self.pad_name_var.get()
        auto_shrink = self.auto_shrink_var.get()

        self._set_busy_ui(True, f"正在渲染第 {self.preview_row_idx + 1} 条实时预览图...")

        def _worker():
            try:
                img, eng_label, warns = render_single_preview(
                    ppt_template_path=ppt_path,
                    row_data=row_data,
                    mode=mode,
                    field_configs=field_cfgs,
                    legacy_columns=legacy_cols,
                    search_dirs=search_dirs,
                    engine_pref=engine_code,
                    preview_dpi=200,
                    image_fit_mode=fit_mode,
                    pad_two_char_name=pad_name,
                    auto_shrink=auto_shrink,
                )
                self.msg_queue.put({
                    "type": "preview_done",
                    "image": img,
                    "engine": eng_label,
                    "warnings": warns,
                })
            except Exception as e:
                self.msg_queue.put({"type": "error", "message": f"预览渲染失败：{e}"})

        self.worker_thread = threading.Thread(target=_worker, daemon=True)
        self.worker_thread.start()

    def _redraw_preview_canvas(self):
        self.preview_canvas.delete("all")
        cw = self.preview_canvas.winfo_width()
        ch = self.preview_canvas.winfo_height()
        if cw < 20 or ch < 20:
            return
        if self.preview_pil_img is None:
            self.preview_canvas.create_text(
                cw // 2,
                ch // 2,
                text="暂无预览图像\n点击右上角“渲染预览”查看真实合成效果",
                fill="#64748B",
                font=("Microsoft YaHei UI", 10),
                justify="center",
            )
            return

        iw, ih = self.preview_pil_img.size
        pad = 18
        scale = min((cw - pad * 2) / iw, (ch - pad * 2) / ih)
        nw = max(1, int(iw * scale))
        nh = max(1, int(ih * scale))
        resized = self.preview_pil_img.resize((nw, nh), Image.Resampling.LANCZOS)
        self.preview_tk_img = ImageTk.PhotoImage(resized)

        cx, cy = cw // 2, ch // 2
        # 绘制浅阴影衬底增强卡片立体感
        self.preview_canvas.create_rectangle(
            cx - nw // 2 + 3, cy - nh // 2 + 3, cx + nw // 2 + 3, cy + nh // 2 + 3, fill="#94A3B8", outline=""
        )
        self.preview_canvas.create_image(cx, cy, image=self.preview_tk_img, anchor="center")

    def start_batch_generation(self):
        if self.worker_thread and self.worker_thread.is_alive():
            return

        ppt_path = self.ppt_path_var.get().strip()
        if not ppt_path or not os.path.exists(ppt_path):
            messagebox.showerror("错误", "请先选择有效的 PPT 模板文件")
            return
        if not self.excel_data or not self.excel_data["rows"]:
            messagebox.showerror("错误", "请先选择包含数据的名单表格文件")
            return

        out_dir = self.out_dir_var.get().strip()
        if not out_dir:
            out_dir = os.path.join(os.path.dirname(os.path.abspath(ppt_path)), "批量出图结果")
            self.out_dir_var.set(out_dir)

        # 生成前自动执行一次字体与生僻字预检
        font_ok = self.run_font_preflight()
        if not font_ok:
            proceed = messagebox.askyesno(
                "检测到缺失字体",
                "预检发现当前电脑未安装 PPT 模板使用的部分字体（详见右下角日志）。\n"
                "直接出图会导致该字体被自动替换为系统默认字体。\n\n是否仍要继续批量生成？",
            )
            if not proceed:
                return

        params = {
            "ppt_template_path": ppt_path,
            "rows_data": self.excel_data["rows"],
            "output_dir": out_dir,
            "filename_pattern": self.filename_pat_var.get().strip() or "{序号}_{{姓名}}",
            "mode": self.mode_var.get(),
            "field_configs": self._collect_field_configs(),
            "legacy_columns": self._collect_legacy_columns(),
            "search_dirs": self._get_search_dirs(),
            "engine_pref": ENGINE_OPTIONS.get(self.engine_var.get(), "auto"),
            "export_png": self.exp_png_var.get(),
            "export_jpg": self.exp_jpg_var.get(),
            "export_pptx": self.exp_pptx_var.get(),
            "export_pdf": self.exp_pdf_var.get(),
            "export_a4_sheet": self.exp_a4_var.get(),
            "target_dpi": DPI_OPTIONS.get(self.dpi_var.get(), 300),
            "image_fit_mode": FIT_DISPLAY_TO_CODE.get(self.img_fit_var.get(), "cover"),
            "pad_two_char_name": self.pad_name_var.get(),
            "auto_shrink": self.auto_shrink_var.get(),
        }

        self.cancel_event.clear()
        self._set_busy_ui(True, "正在启动批量合成任务...")

        def _worker():
            try:
                res = run_batch_pipeline(
                    **params,
                    progress_cb=lambda cur, tot, msg: self.msg_queue.put(
                        {"type": "progress", "value": cur, "max": tot, "text": msg}
                    ),
                    cancel_check=self.cancel_event.is_set,
                )
                self.msg_queue.put({"type": "batch_done", "result": res})
            except InterruptedError as ie:
                self.msg_queue.put({"type": "cancelled", "message": str(ie)})
            except Exception as e:
                self.msg_queue.put({"type": "error", "message": str(e)})

        self.worker_thread = threading.Thread(target=_worker, daemon=True)
        self.worker_thread.start()

    def stop_worker(self):
        self.cancel_event.set()
        self.status_var.set("正在安全中止任务，请稍候...")

    def _set_busy_ui(self, busy: bool, status_text: str = ""):
        self.btn_start.configure(state="disabled" if busy else "normal")
        self.btn_preview.configure(state="disabled" if busy else "normal")
        self.btn_font_check.configure(state="disabled" if busy else "normal")
        self.btn_stop.configure(state="normal" if busy else "disabled")
        if status_text:
            self.status_var.set(status_text)

    def _poll_queue(self):
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                mtype = msg.get("type")

                if mtype == "progress":
                    self.progress["maximum"] = msg["max"]
                    self.progress["value"] = msg["value"]
                    self.status_var.set(msg["text"])

                elif mtype == "preview_done":
                    self._set_busy_ui(False, "预览渲染完成")
                    self.preview_pil_img = msg["image"]
                    self._redraw_preview_canvas()
                    self.preview_caption_var.set(
                        f"预览就绪（渲染引擎：{msg['engine']} | 第 {self.preview_row_idx + 1} 条记录）"
                    )
                    for w in msg.get("warnings", []):
                        self.log(f"[预览提示] {w}", "warn")

                elif mtype == "batch_done":
                    self._set_busy_ui(False, "批量生成圆满完成！")
                    self.progress["value"] = 100
                    res = msg["result"]
                    px_w, px_h = res["pixel_size"]
                    self.log("══════════════════════════════════════", "ok")
                    self.log(f"[批量完成] 共处理 {res['total_count']} 条记录 | 引擎：{res['engine_used']}", "ok")
                    if res["image_count"]:
                        self.log(f"  • 导出单张高清图片：{res['image_count']} 张（单张分辨率 {px_w}×{px_h} px）", "ok")
                    if res["pptx_path"]:
                        self.log(f"  • 合并 PPTX 文稿：{res['pptx_path']}", "info")
                    if res["pdf_path"]:
                        self.log(f"  • 印刷级矢量 PDF：{res['pdf_path']}", "info")
                    if res["a4_files"]:
                        self.log(f"  • A4 裁切线拼版文件：{len(res['a4_files'])} 个（含汇总 PDF）", "info")
                    for w in res.get("warnings", []):
                        self.log(f"  [注意] {w}", "warn")

                    open_now = messagebox.askyesno(
                        "生成完成",
                        f"已完成 {res['total_count']} 条记录的批量合成！\n"
                        f"保存目录：{res['output_dir']}\n\n"
                        "是否立即打开输出文件夹查看成品？",
                    )
                    if open_now:
                        os.startfile(os.path.abspath(res["output_dir"]))

                elif mtype == "cancelled":
                    self._set_busy_ui(False, "任务已停止")
                    self.progress["value"] = 0
                    self.log(f"[已中止] {msg['message']}", "warn")

                elif mtype == "error":
                    self._set_busy_ui(False, "执行出错")
                    self.progress["value"] = 0
                    self.log(f"[错误] {msg['message']}", "err")
                    messagebox.showerror("执行出错", msg["message"])

        except queue.Empty:
            pass
        finally:
            self.root.after(80, self._poll_queue)


if __name__ == "__main__":
    enable_windows_high_dpi()
    root = tk.Tk()
    app = NameCardGeneratorApp(root)
    root.mainloop()
