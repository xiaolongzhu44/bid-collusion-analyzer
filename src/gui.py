"""Modern DPI-aware Tkinter/ttk desktop GUI for Bid Collusion Analyzer."""

from __future__ import annotations

import os
import queue
import sys
import threading
import tkinter as tk
from collections import defaultdict
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Optional

from src.analyzer import analyze_quotes
from src.demo_generator import generate_demo_quotes
from src.excel_reader import (
    UnsupportedExcelFormatError,
    load_quotes,
    scan_excel_files,
)
from src.exporter import (
    build_aligned_item_matrix,
    export_excel_report,
    export_html_report,
    format_dt,
    format_evidence_list,
    normalize_risk_level,
    score_to_risk_level,
)
from src.models import AnalysisConfig, AnalysisReport, RiskFinding


# ---------------------------------------------------------------------------
# Path & DPI Helpers
# ---------------------------------------------------------------------------

def get_base_dir() -> Path:
    """Resolve runtime resource base directory (supports PyInstaller _MEIPASS)."""
    if getattr(sys, "frozen", False):
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            return Path(meipass)
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_writable_work_dir() -> Path:
    """Resolve a writable directory for demo files and default exports."""
    if getattr(sys, "frozen", False):
        candidate = Path(sys.executable).resolve().parent
    else:
        candidate = Path.cwd()
    try:
        candidate.mkdir(parents=True, exist_ok=True)
        probe = candidate / ".write_probe.tmp"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return candidate
    except OSError:
        fallback = Path.home() / "BidCollusionAnalyzer"
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


def enable_windows_dpi_awareness() -> None:
    """Enable crisp HiDPI rendering on Windows if supported."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        try:
            # PROCESS_PER_MONITOR_DPI_AWARE = 2, SYSTEM_DPI_AWARE = 1
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Color Palette & Fonts
# ---------------------------------------------------------------------------

PALETTE = {
    "bg": "#F1F5F9",
    "surface": "#FFFFFF",
    "surface_alt": "#F8FAFC",
    "border": "#CBD5E1",
    "navy": "#0F2744",
    "primary": "#1D4ED8",
    "primary_hover": "#1E40AF",
    "secondary": "#334155",
    "accent": "#0F766E",
    "text": "#0F172A",
    "muted": "#64748B",
    "high_bg": "#FEE2E2",
    "high_fg": "#B91C1C",
    "med_bg": "#FFEDD5",
    "med_fg": "#C2410C",
    "low_bg": "#DCFCE7",
    "low_fg": "#15803D",
    "anom_bg": "#FEF3C7",
    "anom_fg": "#92400E",
}

FONT_FAMILY = "Microsoft YaHei UI" if sys.platform == "win32" else "Sans"

PARSE_MODES = [
    ("自动识别", "auto"),
    ("多文件单供应商", "multi_file"),
    ("单文件多Sheet", "multi_sheet"),
    ("横向报价对比表", "summary_table"),
]


def _create_app_icon() -> Optional[tk.PhotoImage]:
    """Build a crisp 32x32 in-memory shield/chart icon without external assets."""
    try:
        img = tk.PhotoImage(width=32, height=32)
        img.put("#0F2744", to=(0, 0, 32, 32))
        img.put("#1D4ED8", to=(2, 2, 30, 30))
        img.put("#FFFFFF", to=(7, 17, 11, 25))
        img.put("#FFFFFF", to=(14, 11, 18, 25))
        img.put("#F59E0B", to=(21, 7, 25, 25))
        return img
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Threshold Settings Dialog
# ---------------------------------------------------------------------------

class ThresholdDialog(tk.Toplevel):
    """Modal dialog for configuring AnalysisConfig detection thresholds."""

    def __init__(self, parent: tk.Widget, config: AnalysisConfig, on_save: Callable[[AnalysisConfig], None]) -> None:
        super().__init__(parent)
        self.title("围串标检测阈值设置")
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()
        self.configure(bg=PALETTE["bg"])

        self._on_save = on_save
        self._vars: dict[str, tk.StringVar] = {
            "ratio_tolerance": tk.StringVar(value=str(config.ratio_tolerance)),
            "min_ratio_items": tk.StringVar(value=str(config.min_ratio_items)),
            "exact_match_min_items": tk.StringVar(value=str(config.exact_match_min_items)),
            "timestamp_window_minutes": tk.StringVar(value=str(config.timestamp_window_minutes)),
            "high_corr_threshold": tk.StringVar(value=str(config.high_corr_threshold)),
            "cover_bid_margin_max": tk.StringVar(value=str(config.cover_bid_margin_max)),
        }

        self._build_ui()
        self._center_over_parent(parent.winfo_toplevel())

    def _build_ui(self) -> None:
        container = ttk.Frame(self, padding=18, style="Card.TFrame")
        container.pack(fill="both", expand=True, padx=12, pady=12)

        ttk.Label(
            container,
            text="算法检测阈值参数配置",
            font=(FONT_FAMILY, 11, "bold"),
            background=PALETTE["surface"],
            foreground=PALETTE["navy"],
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))

        fields = [
            ("ratio_tolerance", "固定比例比值容差 (ratio_tolerance)", "例如 0.015 表示 ±1.5% 波动内判定为固定倍率"),
            ("min_ratio_items", "固定比例最少共同项数 (min_ratio_items)", "触发固定倍率围标检测的最少匹配清单项数"),
            ("exact_match_min_items", "单价完全一致最少项数 (exact_match_min_items)", "触发报价雷同预警的最少相同单价项数"),
            ("timestamp_window_minutes", "文件时间邻近窗口 (分钟)", "不同供应商文件创建/修改时间差小于该值则预警"),
            ("high_corr_threshold", "高相关性阈值 (Pearson r)", "例如 0.985，高于此值提示价格高度联动"),
            ("cover_bid_margin_max", "陪标上浮幅度上限 (cover_bid_margin_max)", "例如 0.08 表示系统性高出 0%~8% 视作疑似陪标"),
        ]

        for idx, (key, label_text, hint) in enumerate(fields, start=1):
            ttk.Label(
                container,
                text=label_text,
                font=(FONT_FAMILY, 9, "bold"),
                background=PALETTE["surface"],
            ).grid(row=idx * 2 - 1, column=0, sticky="w", pady=(4, 0))
            entry = ttk.Entry(container, textvariable=self._vars[key], width=18)
            entry.grid(row=idx * 2 - 1, column=1, sticky="e", padx=(16, 0), pady=(4, 0))
            ttk.Label(
                container,
                text=hint,
                font=(FONT_FAMILY, 8),
                foreground=PALETTE["muted"],
                background=PALETTE["surface"],
            ).grid(row=idx * 2, column=0, columnspan=2, sticky="w", pady=(0, 6))

        btn_bar = ttk.Frame(container, style="Card.TFrame")
        btn_bar.grid(row=len(fields) * 2 + 1, column=0, columnspan=2, sticky="ew", pady=(12, 0))

        ttk.Button(btn_bar, text="恢复默认", command=self._reset_defaults).pack(side="left")
        ttk.Button(btn_bar, text="取消", command=self.destroy).pack(side="right", padx=(8, 0))
        ttk.Button(btn_bar, text="保存设置", style="Primary.TButton", command=self._save).pack(side="right")

    def _center_over_parent(self, parent: tk.Misc) -> None:
        self.update_idletasks()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        w, h = self.winfo_width(), self.winfo_height()
        x = px + max(0, (pw - w) // 2)
        y = py + max(0, (ph - h) // 2)
        self.geometry(f"+{x}+{y}")

    def _reset_defaults(self) -> None:
        defaults = AnalysisConfig()
        self._vars["ratio_tolerance"].set(str(defaults.ratio_tolerance))
        self._vars["min_ratio_items"].set(str(defaults.min_ratio_items))
        self._vars["exact_match_min_items"].set(str(defaults.exact_match_min_items))
        self._vars["timestamp_window_minutes"].set(str(defaults.timestamp_window_minutes))
        self._vars["high_corr_threshold"].set(str(defaults.high_corr_threshold))
        self._vars["cover_bid_margin_max"].set(str(defaults.cover_bid_margin_max))

    def _save(self) -> None:
        try:
            ratio_tol = float(self._vars["ratio_tolerance"].get().strip())
            min_ratio = int(self._vars["min_ratio_items"].get().strip())
            exact_min = int(self._vars["exact_match_min_items"].get().strip())
            ts_win = int(self._vars["timestamp_window_minutes"].get().strip())
            corr_th = float(self._vars["high_corr_threshold"].get().strip())
            cover_max = float(self._vars["cover_bid_margin_max"].get().strip())

            if ratio_tol <= 0 or ratio_tol >= 1:
                raise ValueError("固定比例容差应在 0 到 1 之间。")
            if min_ratio < 2 or exact_min < 1 or ts_win < 1:
                raise ValueError("项数与时间窗口必须为正整数。")
            if not (0.5 <= corr_th <= 1.0):
                raise ValueError("相关系数阈值应在 0.5 到 1.0 之间。")
            if not (0.005 <= cover_max <= 0.5):
                raise ValueError("陪标上浮上限应在 0.005 到 0.5 之间。")

            cfg = AnalysisConfig(
                ratio_tolerance=ratio_tol,
                min_ratio_items=min_ratio,
                exact_match_min_items=exact_min,
                timestamp_window_minutes=ts_win,
                high_corr_threshold=corr_th,
                cover_bid_margin_max=cover_max,
            )
            self._on_save(cfg)
            self.destroy()
        except ValueError as exc:
            messagebox.showerror("参数校验失败", str(exc), parent=self)


# ---------------------------------------------------------------------------
# Main Application Frame / Window
# ---------------------------------------------------------------------------

class BidCollusionApp:
    """Main desktop GUI controller for 围串标风险智能分析系统."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("围串标风险智能分析系统")
        self.root.geometry("1360x860")
        self.root.minsize(1100, 700)
        self.root.configure(bg=PALETTE["bg"])

        self._icon_ref = _create_app_icon()
        if self._icon_ref is not None:
            try:
                self.root.iconphoto(True, self._icon_ref)
            except Exception:
                pass

        self.config = AnalysisConfig()
        self.selected_files: list[str] = []
        self.current_report: Optional[AnalysisReport] = None
        self._findings_by_iid: dict[str, RiskFinding] = {}

        self._worker_queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._is_running = False

        self.parse_mode_var = tk.StringVar(value="自动识别")
        self.status_var = tk.StringVar(value="就绪：请添加供应商报价 Excel 文件，或点击“生成测试报价样本”体验。")
        self.file_count_var = tk.StringVar(value="已选文件：0 个")
        self.sev_filter_var = tk.StringVar(value="全部")
        self.cat_filter_var = tk.StringVar(value="全部")
        self.search_filter_var = tk.StringVar(value="")

        self._setup_styles()
        self._build_layout()
        self.root.after(120, self._poll_worker_queue)

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=(FONT_FAMILY, 9), background=PALETTE["bg"], foreground=PALETTE["text"])
        style.configure("TFrame", background=PALETTE["bg"])
        style.configure("Card.TFrame", background=PALETTE["surface"], relief="flat")
        style.configure("Header.TFrame", background=PALETTE["navy"])

        style.configure(
            "TButton",
            font=(FONT_FAMILY, 9),
            padding=(10, 6),
            background="#E2E8F0",
            foreground=PALETTE["text"],
            borderwidth=0,
        )
        style.map("TButton", background=[("active", "#CBD5E1"), ("disabled", "#F1F5F9")])

        style.configure(
            "Primary.TButton",
            font=(FONT_FAMILY, 10, "bold"),
            padding=(14, 8),
            background=PALETTE["primary"],
            foreground="#FFFFFF",
            borderwidth=0,
        )
        style.map(
            "Primary.TButton",
            background=[("active", PALETTE["primary_hover"]), ("disabled", "#93C5FD")],
            foreground=[("disabled", "#FFFFFF")],
        )

        style.configure(
            "Accent.TButton",
            font=(FONT_FAMILY, 9, "bold"),
            padding=(10, 6),
            background=PALETTE["accent"],
            foreground="#FFFFFF",
            borderwidth=0,
        )
        style.map("Accent.TButton", background=[("active", "#115E59"), ("disabled", "#99F6E4")])

        style.configure("TNotebook", background=PALETTE["bg"], borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            font=(FONT_FAMILY, 10, "bold"),
            padding=(16, 8),
            background="#E2E8F0",
            foreground="#334155",
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", PALETTE["surface"]), ("active", "#CBD5E1")],
            foreground=[("selected", PALETTE["primary"])],
        )

        style.configure(
            "Treeview",
            font=(FONT_FAMILY, 9),
            rowheight=26,
            background=PALETTE["surface"],
            fieldbackground=PALETTE["surface"],
            borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            font=(FONT_FAMILY, 9, "bold"),
            background="#E2E8F0",
            foreground=PALETTE["navy"],
            padding=(6, 6),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", "#0F172A")])

    def _build_layout(self) -> None:
        # Top App Header Bar
        header = ttk.Frame(self.root, style="Header.TFrame", padding=(18, 12))
        header.pack(fill="x")

        title_box = ttk.Frame(header, style="Header.TFrame")
        title_box.pack(side="left")
        ttk.Label(
            title_box,
            text="围串标风险智能分析系统",
            font=(FONT_FAMILY, 15, "bold"),
            background=PALETTE["navy"],
            foreground="#FFFFFF",
        ).pack(anchor="w")
        ttk.Label(
            title_box,
            text="多维招投标报价取证 · 元数据同源校验 · 固定倍率/陪标识别 · 审计报告一键导出",
            font=(FONT_FAMILY, 9),
            background=PALETTE["navy"],
            foreground="#CBD5E1",
        ).pack(anchor="w", pady=(2, 0))

        header_actions = ttk.Frame(header, style="Header.TFrame")
        header_actions.pack(side="right")
        self.btn_export_xlsx = ttk.Button(
            header_actions,
            text="导出Excel分析报告",
            command=self._on_export_excel,
            state="disabled",
        )
        self.btn_export_xlsx.pack(side="left", padx=(0, 8))
        self.btn_export_html = ttk.Button(
            header_actions,
            text="导出HTML可视化报告",
            command=self._on_export_html,
            state="disabled",
        )
        self.btn_export_html.pack(side="left")

        # Bottom Status Bar (pack before expanding body so it never clips on resize)
        status_bar = ttk.Frame(self.root, padding=(12, 6), style="Card.TFrame")
        status_bar.pack(fill="x", side="bottom")
        ttk.Label(
            status_bar,
            textvariable=self.status_var,
            font=(FONT_FAMILY, 9),
            background=PALETTE["surface"],
            foreground=PALETTE["secondary"],
        ).pack(side="left", fill="x", expand=True)
        self.progress = ttk.Progressbar(status_bar, mode="indeterminate", length=180)
        self.progress.pack(side="right", padx=(10, 0))

        # Main Body Split (Left Sidebar + Right Tabbed Area)
        body = ttk.Frame(self.root, padding=(12, 12, 12, 6))
        body.pack(fill="both", expand=True)

        self._build_sidebar(body)
        self._build_main_tabs(body)

    def _build_sidebar(self, parent: ttk.Frame) -> None:
        sidebar = ttk.Frame(parent, width=320, style="Card.TFrame", padding=14)
        sidebar.pack(side="left", fill="y", padx=(0, 12))
        sidebar.pack_propagate(False)

        ttk.Label(
            sidebar,
            text="数据导入与分析控制",
            font=(FONT_FAMILY, 11, "bold"),
            background=PALETTE["surface"],
            foreground=PALETTE["navy"],
        ).pack(anchor="w", pady=(0, 10))

        btn_row1 = ttk.Frame(sidebar, style="Card.TFrame")
        btn_row1.pack(fill="x", pady=(0, 6))
        ttk.Button(btn_row1, text="添加报价文件", command=self._on_add_files).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(btn_row1, text="添加文件夹", command=self._on_add_folder).pack(side="left", fill="x", expand=True, padx=(4, 0))

        btn_row2 = ttk.Frame(sidebar, style="Card.TFrame")
        btn_row2.pack(fill="x", pady=(0, 10))
        ttk.Button(btn_row2, text="生成测试报价样本", style="Accent.TButton", command=self._on_generate_demo).pack(
            side="left", fill="x", expand=True, padx=(0, 4)
        )
        ttk.Button(btn_row2, text="清空列表", command=self._on_clear_files).pack(side="left", padx=(4, 0))

        # Parse mode selector
        mode_frame = ttk.Frame(sidebar, style="Card.TFrame")
        mode_frame.pack(fill="x", pady=(0, 10))
        ttk.Label(mode_frame, text="解析模式：", background=PALETTE["surface"], font=(FONT_FAMILY, 9, "bold")).pack(
            anchor="w", pady=(0, 4)
        )
        self.mode_combo = ttk.Combobox(
            mode_frame,
            textvariable=self.parse_mode_var,
            values=[label for label, _ in PARSE_MODES],
            state="readonly",
        )
        self.mode_combo.pack(fill="x")

        # File listbox
        list_hdr = ttk.Frame(sidebar, style="Card.TFrame")
        list_hdr.pack(fill="x", pady=(2, 4))
        ttk.Label(list_hdr, textvariable=self.file_count_var, background=PALETTE["surface"], font=(FONT_FAMILY, 9, "bold")).pack(
            side="left"
        )
        ttk.Button(list_hdr, text="移除选中", command=self._on_remove_selected).pack(side="right")

        list_wrap = ttk.Frame(sidebar, style="Card.TFrame")
        list_wrap.pack(fill="both", expand=True, pady=(0, 10))
        self.file_listbox = tk.Listbox(
            list_wrap,
            selectmode="extended",
            font=(FONT_FAMILY, 9),
            bg=PALETTE["surface_alt"],
            fg=PALETTE["text"],
            relief="solid",
            borderwidth=1,
            highlightthickness=0,
        )
        sb_y = ttk.Scrollbar(list_wrap, orient="vertical", command=self.file_listbox.yview)
        sb_x = ttk.Scrollbar(list_wrap, orient="horizontal", command=self.file_listbox.xview)
        self.file_listbox.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.file_listbox.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        list_wrap.rowconfigure(0, weight=1)
        list_wrap.columnconfigure(0, weight=1)

        # Threshold summary & button
        self.threshold_label_var = tk.StringVar()
        self._refresh_threshold_summary()
        thresh_box = ttk.Frame(sidebar, style="Card.TFrame")
        thresh_box.pack(fill="x", pady=(0, 10))
        ttk.Label(
            thresh_box,
            textvariable=self.threshold_label_var,
            background=PALETTE["surface_alt"],
            foreground=PALETTE["muted"],
            font=(FONT_FAMILY, 8),
            padding=(8, 6),
            relief="solid",
            borderwidth=1,
            wraplength=272,
            justify="left",
        ).pack(fill="x", pady=(0, 6))
        ttk.Button(thresh_box, text="阈值参数设置...", command=self._on_open_thresholds).pack(fill="x")

        # Primary Analyze button
        self.btn_analyze = ttk.Button(
            sidebar,
            text="开始风险分析",
            style="Primary.TButton",
            command=self._on_start_analysis,
        )
        self.btn_analyze.pack(fill="x")

    def _build_main_tabs(self, parent: ttk.Frame) -> None:
        self.notebook = ttk.Notebook(parent)
        self.notebook.pack(side="left", fill="both", expand=True)

        self.tab_overview = ttk.Frame(self.notebook, padding=12)
        self.tab_findings = ttk.Frame(self.notebook, padding=12)
        self.tab_matrix = ttk.Frame(self.notebook, padding=12)
        self.tab_metadata = ttk.Frame(self.notebook, padding=12)

        self.notebook.add(self.tab_overview, text="  风险总览  ")
        self.notebook.add(self.tab_findings, text="  风险明细与证据  ")
        self.notebook.add(self.tab_matrix, text="  报价对比矩阵  ")
        self.notebook.add(self.tab_metadata, text="  文件元数据取证  ")

        self._build_overview_tab()
        self._build_findings_tab()
        self._build_matrix_tab()
        self._build_metadata_tab()

    # ------------------------------------------------------------------
    # Tab 1: 风险总览
    # ------------------------------------------------------------------

    def _build_overview_tab(self) -> None:
        # Top KPI Cards
        kpi_row = ttk.Frame(self.tab_overview)
        kpi_row.pack(fill="x", pady=(0, 10))

        self.kpi_score_var = tk.StringVar(value="--")
        self.kpi_level_var = tk.StringVar(value="待分析")
        self.kpi_suppliers_var = tk.StringVar(value="0")
        self.kpi_items_var = tk.StringVar(value="0")
        self.kpi_findings_var = tk.StringVar(value="高:0  中:0  低:0")

        # Overall score hero card
        score_card = tk.Frame(kpi_row, bg=PALETTE["surface"], highlightbackground=PALETTE["border"], highlightthickness=1, padx=16, pady=10)
        score_card.pack(side="left", fill="y", padx=(0, 10))
        tk.Label(score_card, text="综合围串标风险评分", bg=PALETTE["surface"], fg=PALETTE["muted"], font=(FONT_FAMILY, 9)).pack(anchor="w")
        score_inner = tk.Frame(score_card, bg=PALETTE["surface"])
        score_inner.pack(anchor="w", pady=(4, 0))
        self.lbl_overall_score = tk.Label(
            score_inner, textvariable=self.kpi_score_var, bg=PALETTE["surface"], fg=PALETTE["navy"], font=(FONT_FAMILY, 24, "bold")
        )
        self.lbl_overall_score.pack(side="left")
        self.lbl_overall_badge = tk.Label(
            score_inner,
            textvariable=self.kpi_level_var,
            bg="#E2E8F0",
            fg="#334155",
            font=(FONT_FAMILY, 10, "bold"),
            padx=10,
            pady=3,
        )
        self.lbl_overall_badge.pack(side="left", padx=(12, 0))

        for title, var in [
            ("参与分析供应商 (家)", self.kpi_suppliers_var),
            ("对齐清单明细 (项)", self.kpi_items_var),
            ("风险线索分布", self.kpi_findings_var),
        ]:
            card = tk.Frame(kpi_row, bg=PALETTE["surface"], highlightbackground=PALETTE["border"], highlightthickness=1, padx=16, pady=10)
            card.pack(side="left", fill="both", expand=True, padx=(0, 10))
            tk.Label(card, text=title, bg=PALETTE["surface"], fg=PALETTE["muted"], font=(FONT_FAMILY, 9)).pack(anchor="w")
            tk.Label(card, textvariable=var, bg=PALETTE["surface"], fg=PALETTE["text"], font=(FONT_FAMILY, 16, "bold")).pack(
                anchor="w", pady=(6, 0)
            )

        # Middle split: Supplier Ranking + Top Suspicious Pairs
        mid = ttk.PanedWindow(self.tab_overview, orient="horizontal")
        mid.pack(fill="both", expand=True, pady=(0, 10))

        sup_frame = ttk.Frame(mid, style="Card.TFrame", padding=10)
        ttk.Label(sup_frame, text="供应商风险评分排名", font=(FONT_FAMILY, 10, "bold"), background=PALETTE["surface"]).pack(
            anchor="w", pady=(0, 6)
        )
        self.tree_suppliers = self._create_treeview(
            sup_frame,
            columns=("rank", "supplier", "score", "level", "declared", "computed"),
            headings={"rank": "排名", "supplier": "供应商名称", "score": "风险分", "level": "风险等级", "declared": "申报总价", "computed": "计算总价"},
            widths={"rank": 48, "supplier": 180, "score": 70, "level": 76, "declared": 110, "computed": 110},
            anchors={"rank": "center", "score": "e", "level": "center", "declared": "e", "computed": "e"},
        )
        mid.add(sup_frame, weight=1)

        pair_frame = ttk.Frame(mid, style="Card.TFrame", padding=10)
        ttk.Label(pair_frame, text="重点疑似关联供应商对", font=(FONT_FAMILY, 10, "bold"), background=PALETTE["surface"]).pack(
            anchor="w", pady=(0, 6)
        )
        self.tree_top_pairs = self._create_treeview(
            pair_frame,
            columns=("pair", "score", "level", "exact", "reasons"),
            headings={"pair": "供应商组合", "score": "关联分", "level": "等级", "exact": "同价项", "reasons": "主要疑点"},
            widths={"pair": 210, "score": 68, "level": 72, "exact": 62, "reasons": 240},
            anchors={"score": "e", "level": "center", "exact": "center"},
        )
        mid.add(pair_frame, weight=1)

        # Bottom Executive Summary
        sum_frame = ttk.Frame(self.tab_overview, style="Card.TFrame", padding=10)
        sum_frame.pack(fill="x")
        ttk.Label(sum_frame, text="智能审计分析结论摘要", font=(FONT_FAMILY, 10, "bold"), background=PALETTE["surface"]).pack(
            anchor="w", pady=(0, 6)
        )
        self.txt_summary = tk.Text(
            sum_frame,
            height=6,
            wrap="word",
            font=(FONT_FAMILY, 9),
            bg=PALETTE["surface_alt"],
            fg=PALETTE["text"],
            relief="solid",
            borderwidth=1,
            padx=8,
            pady=6,
        )
        self.txt_summary.pack(fill="x")
        self.txt_summary.insert("1.0", "尚未执行分析。请导入 Excel 报价文件后点击左侧“开始风险分析”。")
        self.txt_summary.configure(state="disabled")

    # ------------------------------------------------------------------
    # Tab 2: 风险明细与证据
    # ------------------------------------------------------------------

    def _build_findings_tab(self) -> None:
        filter_bar = ttk.Frame(self.tab_findings, style="Card.TFrame", padding=10)
        filter_bar.pack(fill="x", pady=(0, 8))

        ttk.Label(filter_bar, text="严重程度：", background=PALETTE["surface"]).pack(side="left")
        self.cmb_sev = ttk.Combobox(
            filter_bar,
            textvariable=self.sev_filter_var,
            values=["全部", "高风险", "中风险", "低风险"],
            state="readonly",
            width=10,
        )
        self.cmb_sev.pack(side="left", padx=(4, 14))
        self.cmb_sev.bind("<<ComboboxSelected>>", lambda _e: self._apply_findings_filter())

        ttk.Label(filter_bar, text="风险类别：", background=PALETTE["surface"]).pack(side="left")
        self.cmb_cat = ttk.Combobox(
            filter_bar,
            textvariable=self.cat_filter_var,
            values=["全部"],
            state="readonly",
            width=20,
        )
        self.cmb_cat.pack(side="left", padx=(4, 14))
        self.cmb_cat.bind("<<ComboboxSelected>>", lambda _e: self._apply_findings_filter())

        ttk.Label(filter_bar, text="关键字：", background=PALETTE["surface"]).pack(side="left")
        ent_search = ttk.Entry(filter_bar, textvariable=self.search_filter_var, width=22)
        ent_search.pack(side="left", padx=(4, 8))
        ent_search.bind("<KeyRelease>", lambda _e: self._apply_findings_filter())

        ttk.Button(filter_bar, text="重置筛选", command=self._reset_findings_filter).pack(side="left")
        self.lbl_filter_count = ttk.Label(filter_bar, text="", background=PALETTE["surface"], foreground=PALETTE["muted"])
        self.lbl_filter_count.pack(side="right")

        pane = ttk.PanedWindow(self.tab_findings, orient="vertical")
        pane.pack(fill="both", expand=True)

        top_box = ttk.Frame(pane, style="Card.TFrame", padding=8)
        self.tree_findings = self._create_treeview(
            top_box,
            columns=("id", "severity", "category", "title", "suppliers", "impact"),
            headings={"id": "编号", "severity": "等级", "category": "风险类别", "title": "风险标题", "suppliers": "涉及供应商", "impact": "影响分"},
            widths={"id": 84, "severity": 74, "category": 140, "title": 320, "suppliers": 240, "impact": 70},
            anchors={"id": "center", "severity": "center", "impact": "e"},
        )
        self.tree_findings.bind("<<TreeviewSelect>>", self._on_finding_selected)
        pane.add(top_box, weight=3)

        bot_box = ttk.Frame(pane, style="Card.TFrame", padding=10)
        ttk.Label(bot_box, text="风险详情、取证记录与核查建议", font=(FONT_FAMILY, 10, "bold"), background=PALETTE["surface"]).pack(
            anchor="w", pady=(0, 6)
        )
        txt_wrap = ttk.Frame(bot_box, style="Card.TFrame")
        txt_wrap.pack(fill="both", expand=True)
        self.txt_finding_detail = tk.Text(
            txt_wrap,
            wrap="word",
            font=(FONT_FAMILY, 9),
            bg=PALETTE["surface_alt"],
            fg=PALETTE["text"],
            relief="solid",
            borderwidth=1,
            padx=10,
            pady=8,
        )
        sb = ttk.Scrollbar(txt_wrap, orient="vertical", command=self.txt_finding_detail.yview)
        self.txt_finding_detail.configure(yscrollcommand=sb.set)
        self.txt_finding_detail.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.txt_finding_detail.configure(state="disabled")
        pane.add(bot_box, weight=2)

    # ------------------------------------------------------------------
    # Tab 3: 报价对比矩阵
    # ------------------------------------------------------------------

    def _build_matrix_tab(self) -> None:
        pane = ttk.PanedWindow(self.tab_matrix, orient="vertical")
        pane.pack(fill="both", expand=True)

        price_box = ttk.Frame(pane, style="Card.TFrame", padding=10)
        hdr1 = ttk.Frame(price_box, style="Card.TFrame")
        hdr1.pack(fill="x", pady=(0, 6))
        ttk.Label(hdr1, text="分项报价单价横向对比表", font=(FONT_FAMILY, 10, "bold"), background=PALETTE["surface"]).pack(side="left")
        ttk.Label(
            hdr1,
            text="（黄色高亮表示同价雷同或数量×单价≠合价异常）",
            font=(FONT_FAMILY, 8),
            foreground=PALETTE["anom_fg"],
            background=PALETTE["surface"],
        ).pack(side="left", padx=(8, 0))
        self.price_matrix_container = ttk.Frame(price_box, style="Card.TFrame")
        self.price_matrix_container.pack(fill="both", expand=True)
        self.tree_prices: Optional[ttk.Treeview] = None
        pane.add(price_box, weight=3)

        pair_box = ttk.Frame(pane, style="Card.TFrame", padding=10)
        ttk.Label(pair_box, text="供应商两两关联指标矩阵", font=(FONT_FAMILY, 10, "bold"), background=PALETTE["surface"]).pack(
            anchor="w", pady=(0, 6)
        )
        self.tree_pair_matrix = self._create_treeview(
            pair_box,
            columns=("sup_a", "sup_b", "score", "level", "common", "exact", "corr", "ratio_mean", "ratio_cv", "reasons"),
            headings={
                "sup_a": "供应商 A",
                "sup_b": "供应商 B",
                "score": "风险分",
                "level": "等级",
                "common": "共同项",
                "exact": "同价项",
                "corr": "相关系数",
                "ratio_mean": "均比值(B/A)",
                "ratio_cv": "比值CV",
                "reasons": "核心疑点",
            },
            widths={
                "sup_a": 140,
                "sup_b": 140,
                "score": 64,
                "level": 68,
                "common": 62,
                "exact": 62,
                "corr": 78,
                "ratio_mean": 88,
                "ratio_cv": 78,
                "reasons": 240,
            },
            anchors={"score": "e", "level": "center", "common": "center", "exact": "center", "corr": "e", "ratio_mean": "e", "ratio_cv": "e"},
        )
        pane.add(pair_box, weight=2)

    # ------------------------------------------------------------------
    # Tab 4: 文件元数据取证
    # ------------------------------------------------------------------

    def _build_metadata_tab(self) -> None:
        box = ttk.Frame(self.tab_metadata, style="Card.TFrame", padding=10)
        box.pack(fill="both", expand=True)
        hdr = ttk.Frame(box, style="Card.TFrame")
        hdr.pack(fill="x", pady=(0, 6))
        ttk.Label(hdr, text="报价文件数字属性与元数据取证", font=(FONT_FAMILY, 10, "bold"), background=PALETTE["surface"]).pack(side="left")
        ttk.Label(
            hdr,
            text="（黄色高亮行表示与其他供应商存在相同作者、修改人或文件指纹）",
            font=(FONT_FAMILY, 8),
            foreground=PALETTE["anom_fg"],
            background=PALETTE["surface"],
        ).pack(side="left", padx=(8, 0))

        self.tree_metadata = self._create_treeview(
            box,
            columns=("supplier", "file", "author", "modifier", "company", "created", "modified", "formulas", "hardcoded", "style", "sha256"),
            headings={
                "supplier": "供应商名称",
                "file": "文件名",
                "author": "作者 (Author)",
                "modifier": "最后修改人",
                "company": "公司 (Company)",
                "created": "创建时间",
                "modified": "修改时间",
                "formulas": "公式数",
                "hardcoded": "硬编码合价",
                "style": "样式指纹",
                "sha256": "SHA256",
            },
            widths={
                "supplier": 150,
                "file": 170,
                "author": 90,
                "modifier": 90,
                "company": 120,
                "created": 135,
                "modified": 135,
                "formulas": 60,
                "hardcoded": 76,
                "style": 110,
                "sha256": 140,
            },
            anchors={"formulas": "center", "hardcoded": "center"},
        )

    # ------------------------------------------------------------------
    # Reusable Treeview Helper
    # ------------------------------------------------------------------

    def _create_treeview(
        self,
        parent: ttk.Frame,
        columns: tuple[str, ...],
        headings: dict[str, str],
        widths: dict[str, int],
        anchors: Optional[dict[str, str]] = None,
    ) -> ttk.Treeview:
        wrap = ttk.Frame(parent, style="Card.TFrame")
        wrap.pack(fill="both", expand=True)

        tree = ttk.Treeview(wrap, columns=columns, show="headings", selectmode="browse")
        sb_y = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        sb_x = ttk.Scrollbar(wrap, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        anchors = anchors or {}
        for col in columns:
            tree.heading(col, text=headings.get(col, col))
            tree.column(col, width=widths.get(col, 100), minwidth=50, anchor=anchors.get(col, "w"))

        tree.tag_configure("高风险", background=PALETTE["high_bg"], foreground=PALETTE["high_fg"])
        tree.tag_configure("中风险", background=PALETTE["med_bg"], foreground=PALETTE["med_fg"])
        tree.tag_configure("低风险", background=PALETTE["low_bg"], foreground=PALETTE["low_fg"])
        tree.tag_configure("anomaly", background=PALETTE["anom_bg"], foreground=PALETTE["anom_fg"])
        tree.tag_configure("even", background=PALETTE["surface_alt"])

        tree.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        return tree

    # ------------------------------------------------------------------
    # Sidebar Actions
    # ------------------------------------------------------------------

    def _refresh_file_listbox(self) -> None:
        self.file_listbox.delete(0, "end")
        for fp in self.selected_files:
            p = Path(fp)
            self.file_listbox.insert("end", f"{p.name}   [{p.parent}]")
        self.file_count_var.set(f"已选文件：{len(self.selected_files)} 个")

    def add_files(self, paths: list[str]) -> int:
        """Add file paths into the file list, deduplicating while preserving order."""
        existing = {os.path.normcase(os.path.abspath(p)) for p in self.selected_files}
        added = 0
        for raw in paths:
            if not raw:
                continue
            norm = os.path.normcase(os.path.abspath(raw))
            if norm not in existing and Path(raw).is_file():
                self.selected_files.append(str(Path(raw).resolve()))
                existing.add(norm)
                added += 1
        self._refresh_file_listbox()
        return added

    def _on_add_files(self) -> None:
        files = filedialog.askopenfilenames(
            parent=self.root,
            title="选择供应商报价 Excel 文件",
            filetypes=[("Excel 工作簿", "*.xlsx *.xlsm *.xltx *.xltm"), ("所有文件", "*.*")],
        )
        if files:
            added = self.add_files(list(files))
            self.status_var.set(f"已添加 {added} 个文件，当前共 {len(self.selected_files)} 个文件。")

    def _on_add_folder(self) -> None:
        folder = filedialog.askdirectory(parent=self.root, title="选择包含报价 Excel 的文件夹")
        if not folder:
            return
        try:
            scanned = scan_excel_files(folder)
        except Exception as exc:
            messagebox.showerror("扫描失败", f"扫描文件夹失败：{exc}", parent=self.root)
            return
        valid = [f for f in scanned if Path(f).suffix.lower() != ".xls"]
        skipped_xls = len(scanned) - len(valid)
        added = self.add_files(valid)
        msg = f"从文件夹扫描并新增 {added} 个 Excel 文件。"
        if skipped_xls:
            msg += f"（已跳过 {skipped_xls} 个旧版 .xls 文件，请另存为 .xlsx）"
        self.status_var.set(msg)

    def _on_remove_selected(self) -> None:
        sel = list(self.file_listbox.curselection())
        if not sel:
            return
        for idx in reversed(sel):
            if 0 <= idx < len(self.selected_files):
                self.selected_files.pop(idx)
        self._refresh_file_listbox()
        self.status_var.set(f"已移除选中文件，当前剩余 {len(self.selected_files)} 个。")

    def _on_clear_files(self) -> None:
        self.selected_files.clear()
        self._refresh_file_listbox()
        self.status_var.set("已清空待分析文件列表。")

    def generate_demo_and_load(self) -> list[str]:
        """Generate demo quotation workbooks and load them into the list."""
        demo_dir = get_writable_work_dir() / "demo_quotes"
        paths = generate_demo_quotes(demo_dir)
        self.selected_files.clear()
        self.add_files(paths)
        self.parse_mode_var.set("自动识别")
        self.status_var.set(f"已生成并加载 {len(paths)} 份测试报价样本（含正常竞争、固定倍率围标及陪标方）：{demo_dir}")
        return paths

    def _on_generate_demo(self) -> None:
        try:
            paths = self.generate_demo_and_load()
            messagebox.showinfo(
                "测试样本已生成",
                f"已在以下目录生成 {len(paths)} 份模拟投标报价单并自动导入：\n{Path(paths[0]).parent}\n\n可直接点击“开始风险分析”查看检测效果。",
                parent=self.root,
            )
        except Exception as exc:
            messagebox.showerror("生成失败", f"生成测试报价样本失败：{exc}", parent=self.root)

    def _refresh_threshold_summary(self) -> None:
        c = self.config
        self.threshold_label_var.set(
            f"当前阈值：倍率容差 ±{c.ratio_tolerance * 100:.1f}% | 比例最少 {c.min_ratio_items} 项 | "
            f"同价最少 {c.exact_match_min_items} 项 | 时间窗 {c.timestamp_window_minutes} 分钟"
        )

    def _on_open_thresholds(self) -> None:
        def _apply(new_cfg: AnalysisConfig) -> None:
            self.config = new_cfg
            self._refresh_threshold_summary()
            self.status_var.set("已更新算法检测阈值参数。")

        ThresholdDialog(self.root, self.config, _apply)

    # ------------------------------------------------------------------
    # Background Analysis Execution
    # ------------------------------------------------------------------

    def start_analysis(self) -> None:
        """Start loading quotes and running collusion analysis in a worker thread."""
        if self._is_running:
            return
        if not self.selected_files:
            messagebox.showwarning("提示", "请先添加至少一个 Excel 报价文件，或点击“生成测试报价样本”。", parent=self.root)
            return

        files_copy = list(self.selected_files)
        mode_label = self.parse_mode_var.get()
        mode_code = dict(PARSE_MODES).get(mode_label, "auto")
        cfg = self.config

        self._is_running = True
        self.btn_analyze.configure(state="disabled")
        self.btn_export_xlsx.configure(state="disabled")
        self.btn_export_html.configure(state="disabled")
        self.progress.start(12)
        self.status_var.set("正在读取 Excel 报价并执行多维围串标风险分析，请稍候...")

        def _worker() -> None:
            try:
                quotes = load_quotes(files_copy, mode=mode_code)
                if not quotes:
                    raise ValueError("未能从所选文件中识别出有效报价数据，请检查表格格式或切换解析模式。")
                report = analyze_quotes(quotes, cfg)
                self._worker_queue.put(("success", report))
            except UnsupportedExcelFormatError as exc:
                self._worker_queue.put(("error", f"不支持的文件格式：\n{exc}"))
            except Exception as exc:
                self._worker_queue.put(("error", f"分析过程中发生错误：\n{exc}"))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_start_analysis(self) -> None:
        self.start_analysis()

    def _poll_worker_queue(self) -> None:
        try:
            while True:
                kind, payload = self._worker_queue.get_nowait()
                self._is_running = False
                self.progress.stop()
                self.btn_analyze.configure(state="normal")
                if kind == "success":
                    self._render_report(payload)
                    self.btn_export_xlsx.configure(state="normal")
                    self.btn_export_html.configure(state="normal")
                    self.status_var.set(
                        f"分析完成：共 {payload.total_suppliers} 家供应商，综合风险分 {payload.overall_risk_score:.1f}（{normalize_risk_level(payload.overall_risk_level)}），共 {len(payload.findings)} 条线索。"
                    )
                elif kind == "error":
                    self.status_var.set("分析失败，请查看错误提示。")
                    if self.current_report is not None:
                        self.btn_export_xlsx.configure(state="normal")
                        self.btn_export_html.configure(state="normal")
                    messagebox.showerror("分析失败", str(payload), parent=self.root)
        except queue.Empty:
            pass
        self.root.after(120, self._poll_worker_queue)

    # ------------------------------------------------------------------
    # Report Rendering
    # ------------------------------------------------------------------

    def _render_report(self, report: AnalysisReport) -> None:
        self.current_report = report
        self._render_overview(report)
        self._render_findings(report)
        self._render_matrix(report)
        self._render_metadata(report)

    def _render_overview(self, report: AnalysisReport) -> None:
        level = normalize_risk_level(report.overall_risk_level)
        self.kpi_score_var.set(f"{report.overall_risk_score:.1f}")
        self.kpi_level_var.set(level)

        if level == "高风险":
            bg, fg = PALETTE["high_bg"], PALETTE["high_fg"]
        elif level == "中风险":
            bg, fg = PALETTE["med_bg"], PALETTE["med_fg"]
        else:
            bg, fg = PALETTE["low_bg"], PALETTE["low_fg"]
        self.lbl_overall_score.configure(fg=fg)
        self.lbl_overall_badge.configure(bg=bg, fg=fg)

        high_c = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "高风险")
        med_c = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "中风险")
        low_c = sum(1 for f in report.findings if normalize_risk_level(f.severity) == "低风险")

        self.kpi_suppliers_var.set(str(report.total_suppliers))
        self.kpi_items_var.set(str(report.total_items))
        self.kpi_findings_var.set(f"高:{high_c}  中:{med_c}  低:{low_c}")

        # Supplier ranking tree
        self.tree_suppliers.delete(*self.tree_suppliers.get_children())
        quote_map = {q.supplier_name: q for q in report.quotes}
        all_sups = list(report.supplier_scores.keys()) or [q.supplier_name for q in report.quotes]
        sorted_sups = sorted(all_sups, key=lambda s: report.supplier_scores.get(s, 0.0), reverse=True)
        for rank, s_name in enumerate(sorted_sups, 1):
            sc = float(report.supplier_scores.get(s_name, 0.0))
            lvl = score_to_risk_level(sc)
            q = quote_map.get(s_name)
            dec = f"{q.declared_total:,.2f}" if q and q.declared_total is not None else "-"
            comp = f"{q.computed_total:,.2f}" if q else "-"
            self.tree_suppliers.insert(
                "",
                "end",
                values=(rank, s_name, f"{sc:.1f}", lvl, dec, comp),
                tags=(lvl,),
            )

        # Top suspicious pairs
        self.tree_top_pairs.delete(*self.tree_top_pairs.get_children())
        sorted_pairs = sorted(report.pair_summaries, key=lambda p: p.risk_score, reverse=True)
        for p in sorted_pairs[:12]:
            lvl = normalize_risk_level(p.risk_level)
            reasons = "；".join(p.key_reasons) if p.key_reasons else "无明显异常"
            self.tree_top_pairs.insert(
                "",
                "end",
                values=(f"{p.supplier_a} ↔ {p.supplier_b}", f"{p.risk_score:.1f}", lvl, p.exact_price_matches, reasons),
                tags=(lvl,),
            )

        self.txt_summary.configure(state="normal")
        self.txt_summary.delete("1.0", "end")
        self.txt_summary.insert("1.0", report.summary_text or "暂无摘要。")
        self.txt_summary.configure(state="disabled")

    def _render_findings(self, report: AnalysisReport) -> None:
        cats = sorted({f.category for f in report.findings if f.category})
        self.cmb_cat.configure(values=["全部"] + cats)
        self.sev_filter_var.set("全部")
        self.cat_filter_var.set("全部")
        self.search_filter_var.set("")
        self._apply_findings_filter()

    def _reset_findings_filter(self) -> None:
        self.sev_filter_var.set("全部")
        self.cat_filter_var.set("全部")
        self.search_filter_var.set("")
        self._apply_findings_filter()

    def _apply_findings_filter(self) -> None:
        self.tree_findings.delete(*self.tree_findings.get_children())
        self._findings_by_iid.clear()
        self._set_finding_detail_text("请在上方列表中点击任意风险条目以查看详细证据与核查建议。")

        if self.current_report is None:
            self.lbl_filter_count.configure(text="")
            return

        sev_f = self.sev_filter_var.get()
        cat_f = self.cat_filter_var.get()
        kw = self.search_filter_var.get().strip().lower()

        shown = 0
        for idx, f in enumerate(self.current_report.findings):
            lvl = normalize_risk_level(f.severity)
            if sev_f != "全部" and lvl != sev_f:
                continue
            if cat_f != "全部" and f.category != cat_f:
                continue
            if kw:
                hay = f"{f.finding_id} {f.category} {f.title} {f.description} {' '.join(f.involved_suppliers)}".lower()
                if kw not in hay:
                    continue

            iid = f"f_{idx}"
            self._findings_by_iid[iid] = f
            self.tree_findings.insert(
                "",
                "end",
                iid=iid,
                values=(
                    f.finding_id,
                    lvl,
                    f.category,
                    f.title,
                    "、".join(f.involved_suppliers) or "-",
                    f"+{f.score_impact:.1f}",
                ),
                tags=(lvl,),
            )
            shown += 1

        self.lbl_filter_count.configure(text=f"显示 {shown} / {len(self.current_report.findings)} 条")
        children = self.tree_findings.get_children()
        if children:
            self.tree_findings.selection_set(children[0])
            self._on_finding_selected()

    def _on_finding_selected(self, _event: Any = None) -> None:
        sel = self.tree_findings.selection()
        if not sel:
            return
        f = self._findings_by_iid.get(sel[0])
        if f is None:
            return
        lvl = normalize_risk_level(f.severity)
        ev_text = format_evidence_list(f.evidence)
        content = (
            f"【{f.finding_id}】 {f.title}\n"
            f"严重程度：{lvl}    |    风险类别：{f.category}    |    评分影响：+{f.score_impact:.1f}\n"
            f"涉及供应商：{'、'.join(f.involved_suppliers) if f.involved_suppliers else '-'}\n"
            f"{'-' * 72}\n"
            f"【风险说明】\n{f.description}\n\n"
            f"【取证详情】\n{ev_text}\n\n"
            f"【核查建议】\n{f.recommendation or '建议结合原始招标与投标文件人工复核。'}"
        )
        self._set_finding_detail_text(content)

    def _set_finding_detail_text(self, text: str) -> None:
        self.txt_finding_detail.configure(state="normal")
        self.txt_finding_detail.delete("1.0", "end")
        self.txt_finding_detail.insert("1.0", text)
        self.txt_finding_detail.configure(state="disabled")

    def _render_matrix(self, report: AnalysisReport) -> None:
        # Rebuild dynamic price comparison Treeview for current suppliers
        for child in self.price_matrix_container.winfo_children():
            child.destroy()

        s_names, matrix_rows = build_aligned_item_matrix(report.quotes)
        sup_cols = [f"sup_{i}" for i in range(len(s_names))]
        cols = ("idx", "name", "spec", "unit", "qty", *sup_cols, "spread", "flag")

        headings: dict[str, str] = {
            "idx": "序号",
            "name": "项目名称",
            "spec": "规格型号",
            "unit": "单位",
            "qty": "数量",
            "spread": "最高/最低比",
            "flag": "异常标记",
        }
        widths: dict[str, int] = {
            "idx": 46,
            "name": 170,
            "spec": 150,
            "unit": 54,
            "qty": 66,
            "spread": 86,
            "flag": 120,
        }
        anchors: dict[str, str] = {"idx": "center", "unit": "center", "qty": "e", "spread": "e", "flag": "center"}

        for i, s_name in enumerate(s_names):
            col_id = f"sup_{i}"
            short = s_name if len(s_name) <= 14 else s_name[:12] + "…"
            headings[col_id] = short
            widths[col_id] = 115
            anchors[col_id] = "e"

        self.tree_prices = self._create_treeview(
            self.price_matrix_container,
            columns=cols,
            headings=headings,
            widths=widths,
            anchors=anchors,
        )

        for idx, mr in enumerate(matrix_rows, 1):
            flags = []
            if mr["has_exact_match"]:
                flags.append("同价")
            if mr["has_calc_mismatch"]:
                flags.append("算术异常")
            flag_str = " / ".join(flags) if flags else "正常"

            row_vals: list[Any] = [
                idx,
                mr["item_name"],
                mr["spec"] or "-",
                mr["unit"] or "-",
                f"{mr['quantity']:g}" if isinstance(mr["quantity"], (int, float)) else "-",
            ]
            for s_name in s_names:
                p = mr["prices"].get(s_name)
                row_vals.append(f"{p:,.2f}" if isinstance(p, (int, float)) else "-")
            row_vals.append(f"{mr['price_spread_ratio']:.3f}" if mr["price_spread_ratio"] is not None else "-")
            row_vals.append(flag_str)

            tags: tuple[str, ...] = ("anomaly",) if flags else (("even",) if idx % 2 == 0 else ())
            self.tree_prices.insert("", "end", values=tuple(row_vals), tags=tags)

        # Pairwise matrix tree
        self.tree_pair_matrix.delete(*self.tree_pair_matrix.get_children())
        sorted_pairs = sorted(report.pair_summaries, key=lambda p: p.risk_score, reverse=True)
        for p in sorted_pairs:
            lvl = normalize_risk_level(p.risk_level)
            self.tree_pair_matrix.insert(
                "",
                "end",
                values=(
                    p.supplier_a,
                    p.supplier_b,
                    f"{p.risk_score:.1f}",
                    lvl,
                    p.common_items,
                    p.exact_price_matches,
                    f"{p.price_correlation:.4f}",
                    f"{p.ratio_mean:.4f}" if p.ratio_mean is not None else "-",
                    f"{p.ratio_cv:.5f}" if p.ratio_cv is not None else "-",
                    "；".join(p.key_reasons) if p.key_reasons else "-",
                ),
                tags=(lvl,),
            )

    def _render_metadata(self, report: AnalysisReport) -> None:
        self.tree_metadata.delete(*self.tree_metadata.get_children())

        author_cnt: dict[str, int] = defaultdict(int)
        mod_cnt: dict[str, int] = defaultdict(int)
        sha_cnt: dict[str, int] = defaultdict(int)
        for q in report.quotes:
            m = q.metadata
            if m.author and m.author.strip():
                author_cnt[m.author.strip().lower()] += 1
            if m.last_modified_by and m.last_modified_by.strip():
                mod_cnt[m.last_modified_by.strip().lower()] += 1
            if m.sha256 and m.sha256.strip():
                sha_cnt[m.sha256.strip().lower()] += 1

        for idx, q in enumerate(report.quotes):
            m = q.metadata
            is_dup = (
                (m.author and author_cnt.get(m.author.strip().lower(), 0) >= 2)
                or (m.last_modified_by and mod_cnt.get(m.last_modified_by.strip().lower(), 0) >= 2)
                or (m.sha256 and sha_cnt.get(m.sha256.strip().lower(), 0) >= 2)
            )
            tags: tuple[str, ...] = ("anomaly",) if is_dup else (("even",) if idx % 2 == 0 else ())
            self.tree_metadata.insert(
                "",
                "end",
                values=(
                    q.supplier_name,
                    m.file_name,
                    m.author or "-",
                    m.last_modified_by or "-",
                    m.company or "-",
                    format_dt(m.created_time),
                    format_dt(m.modified_time),
                    m.formula_count,
                    m.hardcoded_total_count,
                    m.style_signature or "-",
                    m.sha256 or "-",
                ),
                tags=tags,
            )

    # ------------------------------------------------------------------
    # Report Export Handlers
    # ------------------------------------------------------------------

    def _on_export_excel(self) -> None:
        if self.current_report is None:
            messagebox.showwarning("提示", "请先执行风险分析后再导出报告。", parent=self.root)
            return
        default_name = f"围串标风险分析报告_{self.current_report.created_at.strftime('%Y%m%d_%H%M%S')}.xlsx"
        out_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="保存 Excel 分析报告",
            initialdir=str(get_writable_work_dir()),
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if not out_path:
            return
        try:
            saved = export_excel_report(self.current_report, out_path)
            self.status_var.set(f"已成功导出 Excel 分析报告：{saved}")
            if messagebox.askyesno("导出成功", f"Excel 分析报告已保存至：\n{saved}\n\n是否立即打开文件？", parent=self.root):
                self._open_file_os(saved)
        except Exception as exc:
            messagebox.showerror("导出失败", f"导出 Excel 报告失败：{exc}", parent=self.root)

    def _on_export_html(self) -> None:
        if self.current_report is None:
            messagebox.showwarning("提示", "请先执行风险分析后再导出报告。", parent=self.root)
            return
        default_name = f"围串标风险可视化报告_{self.current_report.created_at.strftime('%Y%m%d_%H%M%S')}.html"
        out_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="保存 HTML 可视化报告",
            initialdir=str(get_writable_work_dir()),
            initialfile=default_name,
            defaultextension=".html",
            filetypes=[("HTML 网页文件", "*.html")],
        )
        if not out_path:
            return
        try:
            saved = export_html_report(self.current_report, out_path)
            self.status_var.set(f"已成功导出 HTML 可视化报告：{saved}")
            if messagebox.askyesno("导出成功", f"HTML 可视化报告已保存至：\n{saved}\n\n是否立即在浏览器中打开？", parent=self.root):
                self._open_file_os(saved)
        except Exception as exc:
            messagebox.showerror("导出失败", f"导出 HTML 报告失败：{exc}", parent=self.root)

    def _open_file_os(self, path: str) -> None:
        try:
            if sys.platform == "win32":
                os.startfile(path)  # type: ignore[attr-defined]
            else:
                import webbrowser
                webbrowser.open(Path(path).as_uri())
        except Exception as exc:
            messagebox.showwarning("打开失败", f"无法自动打开文件：{exc}", parent=self.root)


def launch_gui() -> None:
    """Create the DPI-aware Tkinter root window and start the GUI main loop."""
    enable_windows_dpi_awareness()
    root = tk.Tk()
    BidCollusionApp(root)
    root.mainloop()