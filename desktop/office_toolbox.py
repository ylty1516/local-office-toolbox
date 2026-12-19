# -*- coding: utf-8 -*-
"""
极速离线办公箱 专业版 — Standalone Windows Desktop App
100% Local Privacy-First PDF + Excel Batch Processing Toolkit
Zero network calls, zero file uploads, handles 100+ Excel workbooks & large PDFs effortlessly.
"""
from __future__ import annotations

import os
import sys
import tempfile
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox
from typing import Callable, Dict, List, Optional

import customtkinter as ctk

import engine_excel as xl_eng
import engine_pdf as pdf_eng
import sample_generator

APP_TITLE = "极速离线办公箱 专业版 — 100% 本地离线 PDF + Excel 批处理工具"
FONT_FAMILY = "Microsoft YaHei UI"

COLORS = {
    "sidebar": "#0F172A",
    "sidebar_hover": "#1E293B",
    "bg": "#F5F7FB",
    "card": "#FFFFFF",
    "border": "#E2E8F0",
    "text": "#0F172A",
    "muted": "#64748B",
    "primary": "#2563EB",
    "primary_hover": "#1D4ED8",
    "excel": "#059669",
    "excel_hover": "#047857",
    "danger": "#DC2626",
    "badge_bg": "#ECFDF5",
    "badge_fg": "#065F46",
}

TOOL_DEFS = [
    ("pdf_merge", "pdf", "PDF 合并", "多文件排序与自定义页码范围合并"),
    ("pdf_split", "pdf", "PDF 拆分提取", "按页码分段 / 每 N 页 / 逐页打包 ZIP"),
    ("pdf_watermark", "pdf", "批量中文水印", "矢量斜向中文水印（支持百份批处理）"),
    ("pdf_images", "pdf", "图片 ↔ PDF", "图片批量转 A4 PDF / PDF 转高清 PNG"),
    ("pdf_optimize", "pdf", "压缩与隐私清理", "体积深度压缩 + 彻底抹除作者元数据"),
    ("excel_merge", "excel", "多表智能合并", "百份 Excel/CSV 合并 · 自动加来源列"),
    ("excel_split", "excel", "按列拆分多表", "按部门/区域拆分为格式化 .xlsx + ZIP"),
    ("excel_reconcile", "excel", "两表对账查重", "主键核对 · 四色高亮差异报表与查重"),
]


def get_app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def open_folder_in_explorer(path: str | Path) -> None:
    p = Path(path)
    target = p.parent if p.is_file() else p
    if target.exists():
        try:
            os.startfile(str(target))
        except Exception:
            pass


class OfficeToolboxApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title(APP_TITLE)
        self.geometry("1160x760")
        self.minsize(980, 660)
        self.configure(fg_color=COLORS["bg"])

        self.active_tool = "pdf_merge"
        self.nav_buttons: Dict[str, ctk.CTkButton] = {}
        self.busy = False
        self.last_output_path: Optional[str] = None
        self.sample_dir: Optional[Path] = None

        # Per-tool state
        self.pdf_merge_items: List[Dict] = []  # [{"path": str, "pages": int, "range_var": StringVar}]
        self.pdf_split_file: Optional[str] = None
        self.pdf_wm_files: List[str] = []
        self.img2pdf_files: List[str] = []
        self.pdf2png_file: Optional[str] = None
        self.pdf_opt_files: List[str] = []
        self.xl_merge_files: List[str] = []
        self.xl_split_file: Optional[str] = None
        self.xl_split_parsed: Optional[Dict] = None
        self.xl_rec_file_a: Optional[str] = None
        self.xl_rec_parsed_a: Optional[Dict] = None
        self.xl_rec_file_b: Optional[str] = None
        self.xl_rec_parsed_b: Optional[Dict] = None

        self._build_layout()
        self.select_tool("pdf_merge")

    def _f(self, size: int = 13, weight: str = "normal") -> ctk.CTkFont:
        return ctk.CTkFont(family=FONT_FAMILY, size=size, weight=weight)

    def _build_layout(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # ---- Sidebar ----
        self.sidebar = ctk.CTkFrame(self, width=250, corner_radius=0, fg_color=COLORS["sidebar"])
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        brand_box = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand_box.pack(fill="x", padx=16, pady=(20, 14))
        ctk.CTkLabel(
            brand_box,
            text="极速离线办公箱",
            font=self._f(18, "bold"),
            text_color="#FFFFFF",
            anchor="w",
        ).pack(fill="x")
        ctk.CTkLabel(
            brand_box,
            text="● 专业版 · 100% 本地零上传",
            font=self._f(11, "bold"),
            text_color="#34D399",
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        self._add_nav_section("PDF 离线工具箱", "pdf")
        self._add_nav_section("Excel 离线工具箱", "excel")

        # Sidebar footer badge
        footer = ctk.CTkFrame(self.sidebar, fg_color="#1E293B", corner_radius=12)
        footer.pack(side="bottom", fill="x", padx=14, pady=16)
        ctk.CTkLabel(
            footer,
            text="桌面专业版 · 无限批量",
            font=self._f(12, "bold"),
            text_color="#6EE7B7",
            anchor="w",
        ).pack(fill="x", padx=12, pady=(10, 2))
        ctk.CTkLabel(
            footer,
            text="原生多线程引擎，轻松处理百份\nExcel 合并与大体积 PDF 文件。",
            font=self._f(11),
            text_color="#94A3B8",
            anchor="w",
            justify="left",
        ).pack(fill="x", padx=12, pady=(0, 10))

        # ---- Main Area ----
        self.main_wrap = ctk.CTkFrame(self, fg_color=COLORS["bg"], corner_radius=0)
        self.main_wrap.grid(row=0, column=1, sticky="nsew")
        self.main_wrap.grid_rowconfigure(1, weight=1)
        self.main_wrap.grid_columnconfigure(0, weight=1)

        # Top header bar
        self.topbar = ctk.CTkFrame(self.main_wrap, fg_color=COLORS["card"], corner_radius=0, height=74)
        self.topbar.grid(row=0, column=0, sticky="ew")
        self.topbar.grid_columnconfigure(0, weight=1)

        title_col = ctk.CTkFrame(self.topbar, fg_color="transparent")
        title_col.grid(row=0, column=0, sticky="w", padx=24, pady=12)
        self.lbl_title = ctk.CTkLabel(title_col, text="", font=self._f(19, "bold"), text_color=COLORS["text"], anchor="w")
        self.lbl_title.pack(anchor="w")
        self.lbl_sub = ctk.CTkLabel(title_col, text="", font=self._f(12), text_color=COLORS["muted"], anchor="w")
        self.lbl_sub.pack(anchor="w")

        top_actions = ctk.CTkFrame(self.topbar, fg_color="transparent")
        top_actions.grid(row=0, column=1, sticky="e", padx=24, pady=12)
        self.btn_demo = ctk.CTkButton(
            top_actions,
            text="加载示例文件体验",
            font=self._f(12, "bold"),
            fg_color="#EFF6FF",
            hover_color="#DBEAFE",
            text_color="#1D4ED8",
            border_width=1,
            border_color="#BFDBFE",
            height=34,
            command=self._load_demo_for_current_tool,
        )
        self.btn_demo.pack(side="left", padx=(0, 10))

        badge = ctk.CTkLabel(
            top_actions,
            text="本地离线引擎 · 0 网络请求",
            font=self._f(11, "bold"),
            fg_color=COLORS["badge_bg"],
            text_color=COLORS["badge_fg"],
            corner_radius=16,
            padx=12,
            pady=5,
        )
        badge.pack(side="left")

        # Scrollable Workspace Body
        self.workspace = ctk.CTkScrollableFrame(self.main_wrap, fg_color=COLORS["bg"], corner_radius=0)
        self.workspace.grid(row=1, column=0, sticky="nsew", padx=20, pady=(14, 6))
        self.workspace.grid_columnconfigure(0, weight=1)

        # Bottom Status & Progress Bar
        self.status_bar = ctk.CTkFrame(self.main_wrap, fg_color=COLORS["card"], corner_radius=0, height=58)
        self.status_bar.grid(row=2, column=0, sticky="ew")
        self.status_bar.grid_columnconfigure(0, weight=1)

        left_st = ctk.CTkFrame(self.status_bar, fg_color="transparent")
        left_st.grid(row=0, column=0, sticky="ew", padx=24, pady=8)
        self.lbl_status = ctk.CTkLabel(left_st, text="就绪 — 所有文件仅在本机内存中处理", font=self._f(12), text_color=COLORS["muted"], anchor="w")
        self.lbl_status.pack(fill="x")
        self.progress = ctk.CTkProgressBar(left_st, height=6, progress_color=COLORS["primary"])
        self.progress.pack(fill="x", pady=(4, 0))
        self.progress.set(0)

        self.btn_open_out = ctk.CTkButton(
            self.status_bar,
            text="打开输出目录",
            font=self._f(12, "bold"),
            fg_color="#ECFDF5",
            hover_color="#D1FAE5",
            text_color="#065F46",
            border_width=1,
            border_color="#A7F3D0",
            height=34,
            width=120,
            state="disabled",
            command=lambda: self.last_output_path and open_folder_in_explorer(self.last_output_path),
        )
        self.btn_open_out.grid(row=0, column=1, padx=(8, 24), pady=10)

    def _add_nav_section(self, label: str, group: str) -> None:
        ctk.CTkLabel(
            self.sidebar,
            text=label,
            font=self._f(11, "bold"),
            text_color="#94A3B8",
            anchor="w",
        ).pack(fill="x", padx=20, pady=(12, 4))

        for tid, grp, name, _ in TOOL_DEFS:
            if grp != group:
                continue
            btn = ctk.CTkButton(
                self.sidebar,
                text=f"  {name}",
                font=self._f(13, "bold"),
                anchor="w",
                height=38,
                corner_radius=9,
                fg_color="transparent",
                hover_color=COLORS["sidebar_hover"],
                text_color="#CBD5E1",
                command=lambda t=tid: self.select_tool(t),
            )
            btn.pack(fill="x", padx=12, pady=2)
            self.nav_buttons[tid] = btn

    def select_tool(self, tool_id: str) -> None:
        self.active_tool = tool_id
        for tid, grp, name, desc in TOOL_DEFS:
            btn = self.nav_buttons[tid]
            if tid == tool_id:
                active_bg = COLORS["excel"] if grp == "excel" else COLORS["primary"]
                btn.configure(fg_color=active_bg, text_color="#FFFFFF")
                self.lbl_title.configure(text=name)
                self.lbl_sub.configure(text=desc)
            else:
                btn.configure(fg_color="transparent", text_color="#CBD5E1")
        self._render_workspace()

    def _clear_workspace(self) -> None:
        for child in self.workspace.winfo_children():
            child.destroy()

    def _card(self, parent, title: str) -> ctk.CTkFrame:
        card = ctk.CTkFrame(parent, fg_color=COLORS["card"], corner_radius=14, border_width=1, border_color=COLORS["border"])
        card.pack(fill="x", pady=(0, 14))
        ctk.CTkLabel(card, text=title, font=self._f(14, "bold"), text_color=COLORS["text"], anchor="w").pack(
            fill="x", padx=18, pady=(14, 10)
        )
        return card

    def _set_status(self, pct: int, msg: str, output_path: Optional[str] = None) -> None:
        def _apply():
            self.progress.set(max(0.0, min(1.0, pct / 100.0)))
            self.lbl_status.configure(text=msg)
            if output_path:
                self.last_output_path = output_path
                self.btn_open_out.configure(state="normal")
        self.after(0, _apply)

    def _run_async(self, worker: Callable[[], str], on_done: Optional[Callable[[str], None]] = None) -> None:
        if self.busy:
            return
        self.busy = True
        self._set_status(8, "正在本地执行处理任务...")

        def _thread():
            t0 = time.perf_counter()
            try:
                summary_msg = worker()
                elapsed = int((time.perf_counter() - t0) * 1000)
                self._set_status(100, f"完成（耗时 {elapsed} ms）：{summary_msg}", self.last_output_path)
                if on_done:
                    self.after(0, lambda: on_done(summary_msg))
                self.after(0, lambda: messagebox.showinfo("处理完成", f"{summary_msg}\n\n耗时：{elapsed} ms（100% 本地完成）"))
            except Exception as exc:
                self._set_status(0, f"错误：{exc}")
                self.after(0, lambda e=exc: messagebox.showerror("处理失败", str(e)))
            finally:
                self.busy = False

        threading.Thread(target=_thread, daemon=True).start()

    def _ensure_samples(self) -> Path:
        bundled = get_app_base_dir() / "示例文件"
        if bundled.exists() and (bundled / "PDF示例").exists() and (bundled / "Excel示例").exists():
            return bundled
        if self.sample_dir and self.sample_dir.exists():
            return self.sample_dir
        tmp_dir = Path(tempfile.gettempdir()) / "local_office_toolbox_samples"
        sample_generator.generate_all_samples(tmp_dir)
        self.sample_dir = tmp_dir
        return tmp_dir

    def _load_demo_for_current_tool(self) -> None:
        try:
            sdir = self._ensure_samples()
            t = self.active_tool
            if t == "pdf_merge":
                self.pdf_merge_items = []
                for p in sorted((sdir / "PDF示例").glob("*.pdf"))[:2]:
                    info = pdf_eng.inspect_pdf(p)
                    self.pdf_merge_items.append({"path": str(p), "pages": info["page_count"], "range_var": tk.StringVar(value="")})
            elif t == "pdf_split":
                self.pdf_split_file = str(sdir / "PDF示例" / "03_2026企业运营白皮书_6页.pdf")
            elif t == "pdf_watermark":
                self.pdf_wm_files = [str(p) for p in sorted((sdir / "PDF示例").glob("*.pdf"))[:2]]
            elif t == "pdf_images":
                self.img2pdf_files = [str(p) for p in sorted((sdir / "图片示例").glob("*.png"))]
                self.pdf2png_file = str(sdir / "PDF示例" / "03_2026企业运营白皮书_6页.pdf")
            elif t == "pdf_optimize":
                self.pdf_opt_files = [str(sdir / "PDF示例" / "01_2026Q1财务运营报告.pdf")]
            elif t == "excel_merge":
                self.xl_merge_files = [str(p) for p in sorted((sdir / "Excel示例").glob("合并示例_*.xlsx"))]
            elif t == "excel_split":
                p = sdir / "Excel示例" / "拆分示例_2026Q1全国销售总表.xlsx"
                self.xl_split_file = str(p)
                self.xl_split_parsed = xl_eng.read_spreadsheet(p)
            elif t == "excel_reconcile":
                pa = sdir / "Excel示例" / "对账示例_表A_ERP订单账单.xlsx"
                pb = sdir / "Excel示例" / "对账示例_表B_银行回款流水.xlsx"
                self.xl_rec_file_a = str(pa)
                self.xl_rec_parsed_a = xl_eng.read_spreadsheet(pa)
                self.xl_rec_file_b = str(pb)
                self.xl_rec_parsed_b = xl_eng.read_spreadsheet(pb)
            self._render_workspace()
            self._set_status(0, f"已加载示例文件（来源：{sdir}）")
        except Exception as exc:
            messagebox.showerror("加载示例失败", str(exc))

    # ---- Workspace Renderers ----
    def _render_workspace(self) -> None:
        self._clear_workspace()
        renderer = {
            "pdf_merge": self._view_pdf_merge,
            "pdf_split": self._view_pdf_split,
            "pdf_watermark": self._view_pdf_watermark,
            "pdf_images": self._view_pdf_images,
            "pdf_optimize": self._view_pdf_optimize,
            "excel_merge": self._view_excel_merge,
            "excel_split": self._view_excel_split,
            "excel_reconcile": self._view_excel_reconcile,
        }[self.active_tool]
        renderer()

    def _view_pdf_merge(self) -> None:
        c1 = self._card(self.workspace, "1. 选择要合并的 PDF 文件（可调整顺序并设置单个文件的提取页码）")
        bar = ctk.CTkFrame(c1, fg_color="transparent")
        bar.pack(fill="x", padx=18, pady=(0, 10))

        def add_files():
            paths = filedialog.askopenfilenames(title="选择 PDF 文件", filetypes=[("PDF 文件", "*.pdf")])
            for p in paths:
                info = pdf_eng.inspect_pdf(p)
                self.pdf_merge_items.append({"path": p, "pages": info["page_count"], "range_var": tk.StringVar(value="")})
            self._render_workspace()

        ctk.CTkButton(bar, text="+ 添加 PDF 文件", font=self._f(13, "bold"), fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"], command=add_files).pack(side="left")
        ctk.CTkButton(bar, text="清空列表", font=self._f(12), fg_color="#F1F5F9", hover_color="#E2E8F0", text_color=COLORS["text"], command=lambda: (self.pdf_merge_items.clear(), self._render_workspace())).pack(side="left", padx=10)

        if not self.pdf_merge_items:
            ctk.CTkLabel(c1, text="尚未添加文件。请点击上方「添加 PDF 文件」或右上角「加载示例文件体验」。", font=self._f(12), text_color=COLORS["muted"]).pack(padx=18, pady=(4, 18), anchor="w")
        else:
            for idx, item in enumerate(self.pdf_merge_items):
                row = ctk.CTkFrame(c1, fg_color="#F8FAFC", corner_radius=8, border_width=1, border_color=COLORS["border"])
                row.pack(fill="x", padx=18, pady=4)
                fname = Path(item["path"]).name
                ctk.CTkLabel(row, text=f"{idx + 1}. {fname}（{item['pages']} 页）", font=self._f(12, "bold"), text_color=COLORS["text"], anchor="w").pack(side="left", padx=12, pady=8, fill="x", expand=True)
                ctk.CTkLabel(row, text="页码范围:", font=self._f(11), text_color=COLORS["muted"]).pack(side="left")
                ctk.CTkEntry(row, textvariable=item["range_var"], width=110, placeholder_text="全部 (如 1-2)").pack(side="left", padx=6, pady=6)

                def move(i=idx, d=-1):
                    t = i + d
                    if 0 <= t < len(self.pdf_merge_items):
                        self.pdf_merge_items[i], self.pdf_merge_items[t] = self.pdf_merge_items[t], self.pdf_merge_items[i]
                        self._render_workspace()

                def remove(i=idx):
                    self.pdf_merge_items.pop(i)
                    self._render_workspace()

                ctk.CTkButton(row, text="↑", width=30, height=28, fg_color="#E2E8F0", text_color=COLORS["text"], command=lambda i=idx: move(i, -1)).pack(side="left", padx=2)
                ctk.CTkButton(row, text="↓", width=30, height=28, fg_color="#E2E8F0", text_color=COLORS["text"], command=lambda i=idx: move(i, 1)).pack(side="left", padx=2)
                ctk.CTkButton(row, text="删除", width=48, height=28, fg_color="#FEE2E2", hover_color="#FECACA", text_color="#991B1B", command=remove).pack(side="left", padx=(4, 10))
            ctk.CTkFrame(c1, height=10, fg_color="transparent").pack()

        def run_merge():
            if not self.pdf_merge_items:
                messagebox.showwarning("提示", "请先添加至少一个 PDF 文件")
                return
            out = filedialog.asksaveasfilename(title="保存合并后的 PDF", defaultextension=".pdf", initialfile="合并输出文档.pdf", filetypes=[("PDF 文件", "*.pdf")])
            if not out:
                return
            payload = [(it["path"], it["range_var"].get()) for it in self.pdf_merge_items]

            def work():
                res = pdf_eng.merge_pdfs(payload, out, progress_cb=lambda p, m: self._set_status(p, m))
                self.last_output_path = res["output_path"]
                return f"已合并 {res['source_count']} 个 PDF（共 {res['total_pages']} 页）→ {Path(out).name}"

            self._run_async(work)

        ctk.CTkButton(self.workspace, text="立即合并为单个 PDF", font=self._f(14, "bold"), height=44, fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"], command=run_merge).pack(fill="x", pady=4)

    def _view_pdf_split(self) -> None:
        c1 = self._card(self.workspace, "1. 选择要拆分的 PDF 文件")
        row = ctk.CTkFrame(c1, fg_color="transparent")
        row.pack(fill="x", padx=18, pady=(0, 16))

        def pick():
            p = filedialog.askopenfilename(title="选择 PDF", filetypes=[("PDF 文件", "*.pdf")])
            if p:
                self.pdf_split_file = p
                self._render_workspace()

        ctk.CTkButton(row, text="选择 PDF 文件", font=self._f(13, "bold"), fg_color=COLORS["primary"], command=pick).pack(side="left")
        lbl = f"已选：{Path(self.pdf_split_file).name}（{pdf_eng.inspect_pdf(self.pdf_split_file)['page_count']} 页）" if self.pdf_split_file else "未选择文件"
        ctk.CTkLabel(row, text=lbl, font=self._f(12), text_color=COLORS["text"]).pack(side="left", padx=14)

        c2 = self._card(self.workspace, "2. 拆分规则与输出设置")
        mode_var = tk.StringVar(value="everyN")
        range_var = tk.StringVar(value="1-2; 3-4; 5-6")
        everyn_var = tk.StringVar(value="2")
        zip_var = tk.BooleanVar(value=True)

        f = ctk.CTkFrame(c2, fg_color="transparent")
        f.pack(fill="x", padx=18, pady=(0, 16))
        for val, text in [("everyN", "每 N 页拆分为一个文件"), ("range", "按自定义页码分段（分号 ; 隔开）"), ("single", "逐页拆分为独立 PDF")]:
            ctk.CTkRadioButton(f, text=text, variable=mode_var, value=val, font=self._f(13)).pack(anchor="w", pady=4)

        grid = ctk.CTkFrame(f, fg_color="transparent")
        grid.pack(fill="x", pady=10)
        ctk.CTkLabel(grid, text="每 N 页数值:", font=self._f(12)).grid(row=0, column=0, sticky="w", padx=(0, 8))
        ctk.CTkEntry(grid, textvariable=everyn_var, width=90).grid(row=0, column=1, sticky="w", padx=(0, 24))
        ctk.CTkLabel(grid, text="自定义页码范围:", font=self._f(12)).grid(row=0, column=2, sticky="w", padx=(0, 8))
        ctk.CTkEntry(grid, textvariable=range_var, width=240).grid(row=0, column=3, sticky="w")

        ctk.CTkCheckBox(f, text="拆分后同时打包为一个 ZIP 压缩包", variable=zip_var, font=self._f(12)).pack(anchor="w", pady=(8, 0))

        def run_split():
            if not self.pdf_split_file:
                messagebox.showwarning("提示", "请先选择一个 PDF 文件")
                return
            out_dir = filedialog.askdirectory(title="选择拆分结果保存文件夹")
            if not out_dir:
                return
            zpath = str(Path(out_dir) / f"{Path(self.pdf_split_file).stem}_拆分打包.zip") if zip_var.get() else None

            def work():
                res = pdf_eng.split_pdf(
                    self.pdf_split_file,
                    out_dir,
                    mode=mode_var.get(),
                    range_text=range_var.get(),
                    every_n=int(everyn_var.get() or 1),
                    zip_path=zpath,
                    progress_cb=lambda p, m: self._set_status(p, m),
                )
                self.last_output_path = out_dir
                return f"成功拆分为 {len(res['files'])} 个 PDF 文件" + ("（已打包 ZIP）" if zpath else "")

            self._run_async(work)

        ctk.CTkButton(self.workspace, text="开始拆分 PDF", font=self._f(14, "bold"), height=44, fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"], command=run_split).pack(fill="x", pady=4)

    def _view_pdf_watermark(self) -> None:
        c1 = self._card(self.workspace, "1. 选择要批量添加中文水印的 PDF 文件")
        row = ctk.CTkFrame(c1, fg_color="transparent")
        row.pack(fill="x", padx=18, pady=(0, 12))

        def add():
            paths = filedialog.askopenfilenames(title="选择 PDF（可多选）", filetypes=[("PDF 文件", "*.pdf")])
            if paths:
                self.pdf_wm_files.extend(paths)
                self._render_workspace()

        ctk.CTkButton(row, text="+ 批量添加 PDF", font=self._f(13, "bold"), fg_color=COLORS["primary"], command=add).pack(side="left")
        ctk.CTkButton(row, text="清空", font=self._f(12), fg_color="#F1F5F9", text_color=COLORS["text"], command=lambda: (self.pdf_wm_files.clear(), self._render_workspace())).pack(side="left", padx=10)
        ctk.CTkLabel(row, text=f"已选 {len(self.pdf_wm_files)} 个 PDF 文件（支持无上限批处理）", font=self._f(12), text_color=COLORS["muted"]).pack(side="left", padx=8)

        if self.pdf_wm_files:
            box = ctk.CTkTextbox(c1, height=84, font=self._f(12))
            box.pack(fill="x", padx=18, pady=(0, 14))
            box.insert("1.0", "\n".join(Path(p).name for p in self.pdf_wm_files))
            box.configure(state="disabled")

        c2 = self._card(self.workspace, "2. 中文斜向水印参数设置（真矢量汉字嵌入）")
        g = ctk.CTkFrame(c2, fg_color="transparent")
        g.pack(fill="x", padx=18, pady=(0, 16))
        g.grid_columnconfigure(1, weight=1)
        g.grid_columnconfigure(3, weight=1)

        text_var = tk.StringVar(value="仅供内部查阅 · 严禁外传")
        opacity_var = tk.DoubleVar(value=0.22)
        angle_var = tk.DoubleVar(value=35)
        size_var = tk.DoubleVar(value=28)
        color_var = tk.StringVar(value="#475569 经典灰")
        layout_var = tk.StringVar(value="全页斜向平铺")

        ctk.CTkLabel(g, text="水印文字:", font=self._f(12, "bold")).grid(row=0, column=0, sticky="w", pady=6)
        ctk.CTkEntry(g, textvariable=text_var, font=self._f(13)).grid(row=0, column=1, columnspan=3, sticky="ew", padx=(8, 0), pady=6)

        ctk.CTkLabel(g, text="透明度 (0.05-0.8):", font=self._f(12)).grid(row=1, column=0, sticky="w", pady=6)
        ctk.CTkEntry(g, textvariable=opacity_var, width=100).grid(row=1, column=1, sticky="w", padx=8, pady=6)
        ctk.CTkLabel(g, text="旋转角度 (°):", font=self._f(12)).grid(row=1, column=2, sticky="w", pady=6)
        ctk.CTkEntry(g, textvariable=angle_var, width=100).grid(row=1, column=3, sticky="w", padx=8, pady=6)

        ctk.CTkLabel(g, text="字号 (pt):", font=self._f(12)).grid(row=2, column=0, sticky="w", pady=6)
        ctk.CTkEntry(g, textvariable=size_var, width=100).grid(row=2, column=1, sticky="w", padx=8, pady=6)
        ctk.CTkLabel(g, text="水印颜色:", font=self._f(12)).grid(row=2, column=2, sticky="w", pady=6)
        ctk.CTkComboBox(g, variable=color_var, values=["#475569 经典灰", "#DC2626 警示红", "#2563EB 商务蓝", "#059669 墨绿色"], width=150).grid(row=2, column=3, sticky="w", padx=8, pady=6)

        ctk.CTkLabel(g, text="排列方式:", font=self._f(12)).grid(row=3, column=0, sticky="w", pady=6)
        ctk.CTkComboBox(g, variable=layout_var, values=["全页斜向平铺", "页面居中单个"], width=150).grid(row=3, column=1, sticky="w", padx=8, pady=6)

        def run_wm():
            if not self.pdf_wm_files:
                messagebox.showwarning("提示", "请先添加至少一个 PDF 文件")
                return
            out_dir = filedialog.askdirectory(title="选择加水印后保存目录")
            if not out_dir:
                return
            hex_color = color_var.get().split()[0]
            layout = "center" if "居中" in layout_var.get() else "tiled"

            def work():
                for i, p in enumerate(self.pdf_wm_files):
                    self._set_status(int(((i + 0.5) / len(self.pdf_wm_files)) * 95), f"正在添加水印: {Path(p).name}")
                    out_file = Path(out_dir) / f"{Path(p).stem}_已加水印.pdf"
                    pdf_eng.watermark_pdf(
                        p,
                        out_file,
                        text=text_var.get(),
                        opacity=float(opacity_var.get()),
                        angle=float(angle_var.get()),
                        font_size=float(size_var.get()),
                        color=hex_color,
                        layout=layout,
                    )
                self.last_output_path = out_dir
                return f"已为 {len(self.pdf_wm_files)} 个 PDF 添加中文水印「{text_var.get()}」"

            self._run_async(work)

        ctk.CTkButton(self.workspace, text="批量添加斜向中文水印", font=self._f(14, "bold"), height=44, fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"], command=run_wm).pack(fill="x", pady=4)

    def _view_pdf_images(self) -> None:
        # Part A: Images -> A4 PDF
        c1 = self._card(self.workspace, "功能 A：图片批量合成 A4 PDF（支持 JPG / PNG / WebP）")
        r1 = ctk.CTkFrame(c1, fg_color="transparent")
        r1.pack(fill="x", padx=18, pady=(0, 10))

        def pick_imgs():
            paths = filedialog.askopenfilenames(title="选择图片", filetypes=[("图片文件", "*.png *.jpg *.jpeg *.webp *.bmp")])
            if paths:
                self.img2pdf_files.extend(paths)
                self._render_workspace()

        ctk.CTkButton(r1, text="+ 添加图片", font=self._f(12, "bold"), fg_color=COLORS["primary"], command=pick_imgs).pack(side="left")
        ctk.CTkButton(r1, text="清空", font=self._f(12), fg_color="#F1F5F9", text_color=COLORS["text"], command=lambda: (self.img2pdf_files.clear(), self._render_workspace())).pack(side="left", padx=8)
        ctk.CTkLabel(r1, text=f"已选 {len(self.img2pdf_files)} 张图片", font=self._f(12), text_color=COLORS["muted"]).pack(side="left", padx=8)

        opt1 = ctk.CTkFrame(c1, fg_color="transparent")
        opt1.pack(fill="x", padx=18, pady=(0, 14))
        psize_var = tk.StringVar(value="a4-portrait")
        margin_var = tk.StringVar(value="12")
        ctk.CTkLabel(opt1, text="版式:", font=self._f(12)).pack(side="left")
        ctk.CTkComboBox(opt1, variable=psize_var, values=["a4-portrait", "a4-landscape", "auto"], width=140).pack(side="left", padx=(6, 16))
        ctk.CTkLabel(opt1, text="边距(mm):", font=self._f(12)).pack(side="left")
        ctk.CTkEntry(opt1, textvariable=margin_var, width=60).pack(side="left", padx=(6, 16))

        def run_img2pdf():
            if not self.img2pdf_files:
                messagebox.showwarning("提示", "请先添加图片")
                return
            out = filedialog.asksaveasfilename(title="保存合成 PDF", defaultextension=".pdf", initialfile="图片合成A4.pdf", filetypes=[("PDF 文件", "*.pdf")])
            if not out:
                return

            def work():
                res = pdf_eng.images_to_pdf(self.img2pdf_files, out, page_size=psize_var.get(), margin_mm=float(margin_var.get() or 12), progress_cb=lambda p, m: self._set_status(p, m))
                self.last_output_path = out
                return f"成功将 {res['page_count']} 张图片合成为 PDF"

            self._run_async(work)

        ctk.CTkButton(opt1, text="合成 A4 PDF", font=self._f(13, "bold"), fg_color=COLORS["primary"], command=run_img2pdf).pack(side="right")

        # Part B: PDF -> High-DPI PNG
        c2 = self._card(self.workspace, "功能 B：PDF 逐页导出高清 PNG 图片")
        r2 = ctk.CTkFrame(c2, fg_color="transparent")
        r2.pack(fill="x", padx=18, pady=(0, 10))

        def pick_pdf():
            p = filedialog.askopenfilename(title="选择 PDF", filetypes=[("PDF 文件", "*.pdf")])
            if p:
                self.pdf2png_file = p
                self._render_workspace()

        ctk.CTkButton(r2, text="选择 PDF", font=self._f(12, "bold"), fg_color=COLORS["primary"], command=pick_pdf).pack(side="left")
        ctk.CTkLabel(r2, text=Path(self.pdf2png_file).name if self.pdf2png_file else "未选择 PDF", font=self._f(12)).pack(side="left", padx=12)

        opt2 = ctk.CTkFrame(c2, fg_color="transparent")
        opt2.pack(fill="x", padx=18, pady=(0, 14))
        dpi_var = tk.StringVar(value="180")
        prange_var = tk.StringVar(value="")
        ctk.CTkLabel(opt2, text="导出 DPI:", font=self._f(12)).pack(side="left")
        ctk.CTkComboBox(opt2, variable=dpi_var, values=["144", "180", "240", "300"], width=100).pack(side="left", padx=(6, 16))
        ctk.CTkLabel(opt2, text="页码范围(留空全部):", font=self._f(12)).pack(side="left")
        ctk.CTkEntry(opt2, textvariable=prange_var, width=140, placeholder_text="如 1-3").pack(side="left", padx=(6, 16))

        def run_pdf2png():
            if not self.pdf2png_file:
                messagebox.showwarning("提示", "请先选择 PDF 文件")
                return
            out_dir = filedialog.askdirectory(title="选择 PNG 输出文件夹")
            if not out_dir:
                return
            zpath = str(Path(out_dir) / f"{Path(self.pdf2png_file).stem}_PNG图片包.zip")

            def work():
                res = pdf_eng.pdf_to_pngs(self.pdf2png_file, out_dir, dpi=int(dpi_var.get() or 180), page_range=prange_var.get(), zip_path=zpath, progress_cb=lambda p, m: self._set_status(p, m))
                self.last_output_path = out_dir
                return f"成功导出 {len(res['images'])} 张高清 PNG 图片（已同步打包 ZIP）"

            self._run_async(work)

        ctk.CTkButton(opt2, text="导出高清 PNG", font=self._f(13, "bold"), fg_color=COLORS["excel"], hover_color=COLORS["excel_hover"], command=run_pdf2png).pack(side="right")

    def _view_pdf_optimize(self) -> None:
        c1 = self._card(self.workspace, "1. 选择要压缩优化 / 清理元数据的 PDF 文件")
        r = ctk.CTkFrame(c1, fg_color="transparent")
        r.pack(fill="x", padx=18, pady=(0, 12))

        def pick():
            paths = filedialog.askopenfilenames(title="选择 PDF", filetypes=[("PDF 文件", "*.pdf")])
            if paths:
                self.pdf_opt_files = list(paths)
                self._render_workspace()

        ctk.CTkButton(r, text="选择 PDF 文件（可多选）", font=self._f(13, "bold"), fg_color=COLORS["primary"], command=pick).pack(side="left")
        ctk.CTkLabel(r, text=f"已选 {len(self.pdf_opt_files)} 个文件", font=self._f(12), text_color=COLORS["muted"]).pack(side="left", padx=12)

        if self.pdf_opt_files:
            info = pdf_eng.inspect_pdf(self.pdf_opt_files[0])
            meta = info["metadata"]
            meta_txt = f"首个文件元数据检测 → 标题: {meta['title'] or '空'} | 作者: {meta['author'] or '空'} | 软件: {meta['creator'] or '空'} | 体积: {info['size'] / 1024:.1f} KB"
            ctk.CTkLabel(c1, text=meta_txt, font=self._f(12), text_color="#92400E", fg_color="#FFFBEB", corner_radius=8, padx=12, pady=8, anchor="w").pack(fill="x", padx=18, pady=(0, 14))

        c2 = self._card(self.workspace, "2. 压缩与隐私清理策略")
        f = ctk.CTkFrame(c2, fg_color="transparent")
        f.pack(fill="x", padx=18, pady=(0, 16))
        mode_var = tk.StringVar(value="compress")
        clean_var = tk.BooleanVar(value=True)
        qual_var = tk.StringVar(value="60")

        ctk.CTkRadioButton(f, text="强力图像压缩（大幅缩小扫描件/图片型 PDF 体积）", variable=mode_var, value="compress", font=self._f(12)).pack(anchor="w", pady=4)
        ctk.CTkRadioButton(f, text="无损结构优化（保留纯矢量文字，精简冗余流对象）", variable=mode_var, value="lossless", font=self._f(12)).pack(anchor="w", pady=4)
        qrow = ctk.CTkFrame(f, fg_color="transparent")
        qrow.pack(fill="x", pady=8)
        ctk.CTkLabel(qrow, text="图像压缩质量 (30-85):", font=self._f(12)).pack(side="left")
        ctk.CTkEntry(qrow, textvariable=qual_var, width=80).pack(side="left", padx=8)
        ctk.CTkCheckBox(f, text="彻底清除作者、软件、主题、创建日期等全部隐私元数据", variable=clean_var, font=self._f(12, "bold")).pack(anchor="w", pady=6)

        def run_opt():
            if not self.pdf_opt_files:
                messagebox.showwarning("提示", "请先选择 PDF 文件")
                return
            out_dir = filedialog.askdirectory(title="选择输出目录")
            if not out_dir:
                return

            def work():
                saved_info = []
                for p in self.pdf_opt_files:
                    out_f = Path(out_dir) / f"{Path(p).stem}_已优化.pdf"
                    res = pdf_eng.optimize_and_clean_pdf(p, out_f, mode=mode_var.get(), clean_metadata=clean_var.get(), jpeg_quality=int(qual_var.get() or 60), progress_cb=lambda pc, m: self._set_status(pc, m))
                    saved_info.append(f"{Path(p).name} ({res['original_size']//1024}KB → {res['new_size']//1024}KB)")
                self.last_output_path = out_dir
                return "优化完成：" + "；".join(saved_info[:3])

            self._run_async(work)

        ctk.CTkButton(self.workspace, text="执行压缩与元数据隐私清理", font=self._f(14, "bold"), height=44, fg_color=COLORS["primary"], hover_color=COLORS["primary_hover"], command=run_opt).pack(fill="x", pady=4)

    def _view_excel_merge(self) -> None:
        c1 = self._card(self.workspace, "1. 选择要批量合并的 Excel / CSV 文件（支持 100+ 工作簿一键合并）")
        r = ctk.CTkFrame(c1, fg_color="transparent")
        r.pack(fill="x", padx=18, pady=(0, 12))

        def pick():
            paths = filedialog.askopenfilenames(title="选择 Excel / CSV 文件", filetypes=[("表格文件", "*.xlsx *.xls *.csv")])
            if paths:
                self.xl_merge_files.extend(paths)
                self._render_workspace()

        ctk.CTkButton(r, text="+ 批量添加表格文件", font=self._f(13, "bold"), fg_color=COLORS["excel"], hover_color=COLORS["excel_hover"], command=pick).pack(side="left")
        ctk.CTkButton(r, text="清空列表", font=self._f(12), fg_color="#F1F5F9", text_color=COLORS["text"], command=lambda: (self.xl_merge_files.clear(), self._render_workspace())).pack(side="left", padx=10)
        ctk.CTkLabel(r, text=f"已选 {len(self.xl_merge_files)} 个文件", font=self._f(12), text_color=COLORS["muted"]).pack(side="left")

        if self.xl_merge_files:
            box = ctk.CTkTextbox(c1, height=96, font=self._f(12))
            box.pack(fill="x", padx=18, pady=(0, 14))
            box.insert("1.0", "\n".join(Path(p).name for p in self.xl_merge_files))
            box.configure(state="disabled")

        c2 = self._card(self.workspace, "2. 智能合并规则")
        f = ctk.CTkFrame(c2, fg_color="transparent")
        f.pack(fill="x", padx=18, pady=(0, 16))
        v_all = tk.BooleanVar(value=True)
        v_src = tk.BooleanVar(value=True)
        v_sh = tk.BooleanVar(value=True)
        v_norm = tk.BooleanVar(value=True)
        v_dedup = tk.BooleanVar(value=False)

        ctk.CTkCheckBox(f, text="合并每个工作簿中的全部非空工作表 (Sheet)", variable=v_all, font=self._f(12)).pack(anchor="w", pady=4)
        ctk.CTkCheckBox(f, text="自动新增「来源文件名」列（便于数据溯源）", variable=v_src, font=self._f(12)).pack(anchor="w", pady=4)
        ctk.CTkCheckBox(f, text="自动新增「来源工作表」列", variable=v_sh, font=self._f(12)).pack(anchor="w", pady=4)
        ctk.CTkCheckBox(f, text="智能表头归一化（消除首尾空格与全半角符号差异）", variable=v_norm, font=self._f(12)).pack(anchor="w", pady=4)
        ctk.CTkCheckBox(f, text="自动去除完全重复的数据行", variable=v_dedup, font=self._f(12)).pack(anchor="w", pady=4)

        def run_em():
            if not self.xl_merge_files:
                messagebox.showwarning("提示", "请先添加至少一个 Excel / CSV 文件")
                return
            out = filedialog.asksaveasfilename(title="保存合并汇总表", defaultextension=".xlsx", initialfile="多表智能合并汇总.xlsx", filetypes=[("Excel 工作簿", "*.xlsx")])
            if not out:
                return

            def work():
                res = xl_eng.merge_workbooks(
                    self.xl_merge_files,
                    out,
                    include_all_sheets=v_all.get(),
                    add_source_file=v_src.get(),
                    add_source_sheet=v_sh.get(),
                    normalize_headers_opt=v_norm.get(),
                    deduplicate_rows=v_dedup.get(),
                    progress_cb=lambda p, m: self._set_status(p, m),
                )
                self.last_output_path = out
                return f"成功合并 {res['source_count']} 个文件 / {res['total_sheets']} 个工作表，共 {res['total_rows']} 行数据"

            self._run_async(work)

        ctk.CTkButton(self.workspace, text="一键合并为带样式汇总 .xlsx", font=self._f(14, "bold"), height=44, fg_color=COLORS["excel"], hover_color=COLORS["excel_hover"], command=run_em).pack(fill="x", pady=4)

    def _view_excel_split(self) -> None:
        c1 = self._card(self.workspace, "1. 选择需要按列拆分的总表（Excel / CSV）")
        r = ctk.CTkFrame(c1, fg_color="transparent")
        r.pack(fill="x", padx=18, pady=(0, 14))

        def pick():
            p = filedialog.askopenfilename(title="选择表格", filetypes=[("表格文件", "*.xlsx *.xls *.csv")])
            if p:
                self.xl_split_file = p
                self.xl_split_parsed = xl_eng.read_spreadsheet(p)
                self._render_workspace()

        ctk.CTkButton(r, text="选择总表文件", font=self._f(13, "bold"), fg_color=COLORS["excel"], hover_color=COLORS["excel_hover"], command=pick).pack(side="left")
        lbl = f"{Path(self.xl_split_file).name}（共 {self.xl_split_parsed['total_rows']} 行）" if self.xl_split_parsed else "未选择文件"
        ctk.CTkLabel(r, text=lbl, font=self._f(12)).pack(side="left", padx=14)

        c2 = self._card(self.workspace, "2. 选择拆分依据列与输出规则")
        f = ctk.CTkFrame(c2, fg_color="transparent")
        f.pack(fill="x", padx=18, pady=(0, 16))

        headers = self.xl_split_parsed["sheets"][0]["headers"] if (self.xl_split_parsed and self.xl_split_parsed["sheets"]) else ["请先选择文件"]
        default_col = "所属区域" if "所属区域" in headers else headers[0]
        col_var = tk.StringVar(value=default_col)
        sum_var = tk.BooleanVar(value=True)
        zip_var = tk.BooleanVar(value=True)

        row1 = ctk.CTkFrame(f, fg_color="transparent")
        row1.pack(fill="x", pady=6)
        ctk.CTkLabel(row1, text="按哪一列拆分（如 部门/区域/销售员）:", font=self._f(12, "bold")).pack(side="left")
        ctk.CTkComboBox(row1, variable=col_var, values=headers, width=200).pack(side="left", padx=12)

        ctk.CTkCheckBox(f, text="为每个拆分出的独立工作簿自动添加底部合计行与表头美化", variable=sum_var, font=self._f(12)).pack(anchor="w", pady=6)
        ctk.CTkCheckBox(f, text="拆分完成后自动打包为一份 ZIP 文件（方便群发）", variable=zip_var, font=self._f(12)).pack(anchor="w", pady=4)

        def run_es():
            if not self.xl_split_file:
                messagebox.showwarning("提示", "请先选择总表文件")
                return
            out_dir = filedialog.askdirectory(title="选择拆分结果保存目录")
            if not out_dir:
                return
            zpath = str(Path(out_dir) / f"{Path(self.xl_split_file).stem}_按{col_var.get()}拆分.zip") if zip_var.get() else None

            def work():
                res = xl_eng.split_workbook_by_column(
                    self.xl_split_file,
                    out_dir,
                    column_name=col_var.get(),
                    add_summary_row=sum_var.get(),
                    zip_path=zpath,
                    progress_cb=lambda p, m: self._set_status(p, m),
                )
                self.last_output_path = out_dir
                return f"已按「{col_var.get()}」拆分为 {res['total_groups']} 个格式化 .xlsx 工作簿"

            self._run_async(work)

        ctk.CTkButton(self.workspace, text="一键按列拆分为多个工作簿", font=self._f(14, "bold"), height=44, fg_color=COLORS["excel"], hover_color=COLORS["excel_hover"], command=run_es).pack(fill="x", pady=4)

    def _view_excel_reconcile(self) -> None:
        c1 = self._card(self.workspace, "1. 选择需要智能对账的两张表格（表 A vs 表 B）")
        g = ctk.CTkFrame(c1, fg_color="transparent")
        g.pack(fill="x", padx=18, pady=(0, 14))
        g.grid_columnconfigure(1, weight=1)

        def pick_a():
            p = filedialog.askopenfilename(title="选择表 A（基准表）", filetypes=[("表格文件", "*.xlsx *.xls *.csv")])
            if p:
                self.xl_rec_file_a = p
                self.xl_rec_parsed_a = xl_eng.read_spreadsheet(p)
                self._render_workspace()

        def pick_b():
            p = filedialog.askopenfilename(title="选择表 B（核对表）", filetypes=[("表格文件", "*.xlsx *.xls *.csv")])
            if p:
                self.xl_rec_file_b = p
                self.xl_rec_parsed_b = xl_eng.read_spreadsheet(p)
                self._render_workspace()

        ctk.CTkButton(g, text="选择表 A (基准表)", width=150, font=self._f(12, "bold"), fg_color=COLORS["excel"], command=pick_a).grid(row=0, column=0, pady=6, sticky="w")
        ctk.CTkLabel(g, text=Path(self.xl_rec_file_a).name if self.xl_rec_file_a else "未选择（如 ERP 系统订单表）", font=self._f(12)).grid(row=0, column=1, padx=12, sticky="w")

        ctk.CTkButton(g, text="选择表 B (核对表)", width=150, font=self._f(12, "bold"), fg_color=COLORS["primary"], command=pick_b).grid(row=1, column=0, pady=6, sticky="w")
        ctk.CTkLabel(g, text=Path(self.xl_rec_file_b).name if self.xl_rec_file_b else "未选择（如银行回款对账流水）", font=self._f(12)).grid(row=1, column=1, padx=12, sticky="w")

        c2 = self._card(self.workspace, "2. 主键列与核对容差设置")
        f = ctk.CTkFrame(c2, fg_color="transparent")
        f.pack(fill="x", padx=18, pady=(0, 16))

        cols_a = self.xl_rec_parsed_a["sheets"][0]["headers"] if (self.xl_rec_parsed_a and self.xl_rec_parsed_a["sheets"]) else ["请先选表A"]
        cols_b = self.xl_rec_parsed_b["sheets"][0]["headers"] if (self.xl_rec_parsed_b and self.xl_rec_parsed_b["sheets"]) else ["请先选表B"]
        ka_var = tk.StringVar(value=cols_a[0])
        kb_var = tk.StringVar(value=cols_a[0] if cols_a[0] in cols_b else cols_b[0])
        tol_var = tk.StringVar(value="0")
        ign_var = tk.BooleanVar(value=True)

        r = ctk.CTkFrame(f, fg_color="transparent")
        r.pack(fill="x", pady=6)
        ctk.CTkLabel(r, text="表 A 主键列:", font=self._f(12, "bold")).pack(side="left")
        ctk.CTkComboBox(r, variable=ka_var, values=cols_a, width=160).pack(side="left", padx=(6, 20))
        ctk.CTkLabel(r, text="表 B 主键列:", font=self._f(12, "bold")).pack(side="left")
        ctk.CTkComboBox(r, variable=kb_var, values=cols_b, width=160).pack(side="left", padx=(6, 20))
        ctk.CTkLabel(r, text="数值容差:", font=self._f(12)).pack(side="left")
        ctk.CTkEntry(r, textvariable=tol_var, width=70).pack(side="left", padx=6)

        ctk.CTkCheckBox(f, text="主键与文本忽略首尾空格与字母大小写；自动检测两表内部重复主键", variable=ign_var, font=self._f(12)).pack(anchor="w", pady=(8, 0))

        self.rec_summary_label = ctk.CTkLabel(
            self.workspace,
            text="执行后将自动输出四色高亮 .xlsx（Sheet1 对账汇总 · Sheet2 全量标注 · Sheet3 仅差异项 · Sheet4 重复主键）",
            font=self._f(12),
            text_color=COLORS["muted"],
            anchor="w",
        )
        self.rec_summary_label.pack(fill="x", padx=6, pady=(0, 8))

        def run_rec():
            if not self.xl_rec_file_a or not self.xl_rec_file_b:
                messagebox.showwarning("提示", "请同时选择表 A 和表 B")
                return
            out = filedialog.asksaveasfilename(title="保存彩色对账报表", defaultextension=".xlsx", initialfile="两表智能对账报表.xlsx", filetypes=[("Excel 工作簿", "*.xlsx")])
            if not out:
                return

            def work():
                res = xl_eng.reconcile_tables(
                    self.xl_rec_file_a,
                    self.xl_rec_file_b,
                    out,
                    key_col_a=ka_var.get(),
                    key_col_b=kb_var.get(),
                    ignore_case_spaces=ign_var.get(),
                    tolerance=float(tol_var.get() or 0),
                    progress_cb=lambda p, m: self._set_status(p, m),
                )
                self.last_output_path = out
                s = res["summary"]
                msg = f"完全一致 {s['match']} 条 | 数值有差异 {s['diff']} 条 | 仅表A有 {s['only_a']} 条 | 仅表B有 {s['only_b']} 条 | 表内重复主键 {s['dup_a'] + s['dup_b']} 组"
                self.after(0, lambda: self.rec_summary_label.configure(text="对账结果：" + msg, text_color="#065F46"))
                return msg

            self._run_async(work)

        ctk.CTkButton(self.workspace, text="立即执行两表智能对账并导出四色报表", font=self._f(14, "bold"), height=44, fg_color=COLORS["excel"], hover_color=COLORS["excel_hover"], command=run_rec).pack(fill="x", pady=4)


def run_self_check(out_dir: Path) -> int:
    """Headless self-check for verifying the frozen .exe bundles all PDF/Excel engines cleanly."""
    import json

    out_dir.mkdir(parents=True, exist_ok=True)
    samples = sample_generator.generate_all_samples(out_dir / "samples")
    m_res = pdf_eng.merge_pdfs([(samples["pdf_report"], "1"), (samples["pdf_appendix"], "1-2")], out_dir / "merged.pdf")
    s_res = pdf_eng.split_pdf(samples["pdf_multipage"], out_dir / "split", mode="everyN", every_n=2, zip_path=out_dir / "split.zip")
    w_res = pdf_eng.watermark_pdf(samples["pdf_report"], out_dir / "watermarked.pdf", text="仅供内部查阅")
    i_res = pdf_eng.images_to_pdf([samples["img_1"], samples["img_2"]], out_dir / "imgs.pdf")
    p_res = pdf_eng.pdf_to_pngs(samples["pdf_report"], out_dir / "pngs", dpi=144, page_range="1")
    o_res = pdf_eng.optimize_and_clean_pdf(samples["pdf_report"], out_dir / "clean.pdf", mode="lossless", clean_metadata=True)
    em_res = xl_eng.merge_workbooks([samples["excel_merge_1"], samples["excel_merge_2"]], out_dir / "merged.xlsx")
    es_res = xl_eng.split_workbook_by_column(samples["excel_split"], out_dir / "xl_split", column_name="所属区域", zip_path=out_dir / "xl_split.zip")
    rec_res = xl_eng.reconcile_tables(samples["excel_rec_a"], samples["excel_rec_b"], out_dir / "reconcile.xlsx", key_col_a="订单号")

    report = {
        "status": "ok",
        "pdf_merge_pages": m_res["total_pages"],
        "pdf_split_files": len(s_res["files"]),
        "pdf_watermark_pages": w_res["page_count"],
        "img2pdf_pages": i_res["page_count"],
        "pdf2png_count": len(p_res["images"]),
        "pdf_clean_author": pdf_eng.inspect_pdf(o_res["output_path"])["metadata"]["author"],
        "excel_merge_rows": em_res["total_rows"],
        "excel_split_groups": es_res["total_groups"],
        "excel_reconcile": rec_res["summary"],
    }
    (out_dir / "self_check_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0


def main() -> None:
    if len(sys.argv) >= 2 and sys.argv[1] == "--self-check":
        target = Path(sys.argv[2]) if len(sys.argv) >= 3 else Path(tempfile.mkdtemp(prefix="office_exe_check_"))
        sys.exit(run_self_check(target))
    app = OfficeToolboxApp()
    app.mainloop()


if __name__ == "__main__":
    main()
