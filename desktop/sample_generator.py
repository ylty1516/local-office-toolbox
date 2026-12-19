# -*- coding: utf-8 -*-
"""
极速离线办公箱 — Realistic Chinese Sample PDF / Excel / Image Generator
Used for:
  1. Bundled `示例文件/` in the Pro ZIP package
  2. One-click sample loading inside the Desktop App
  3. Automated E2E verification suite (real extractable Chinese text!)
"""
from __future__ import annotations

from pathlib import Path
from typing import Dict, List

import fitz
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image, ImageDraw, ImageFont

from engine_pdf import find_chinese_font


def _create_chinese_pdf(
    out_path: Path,
    title: str,
    pages_content: List[Dict],
    metadata: Dict | None = None,
) -> Path:
    font_path = find_chinese_font()
    if not font_path:
        raise RuntimeError("未找到中文字体，无法生成中文示例 PDF")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    try:
        total = len(pages_content)
        for idx, spec in enumerate(pages_content):
            page = doc.new_page(width=595.28, height=841.89)
            page.insert_font(fontname="zh", fontfile=font_path)

            accent = spec.get("accent", (0.145, 0.388, 0.922))
            # Top bar + header band
            page.draw_rect(fitz.Rect(0, 0, 595.28, 10), color=None, fill=accent)
            page.draw_rect(fitz.Rect(0, 10, 595.28, 102), color=None, fill=(0.973, 0.980, 0.988))
            page.draw_line(fitz.Point(0, 102), fitz.Point(595.28, 102), color=(0.886, 0.910, 0.941), width=1)

            # Badge + title
            page.insert_text(
                fitz.Point(42, 42),
                spec.get("badge", "示例文档 · 极速离线办公箱"),
                fontsize=11,
                fontname="zh",
                color=accent,
            )
            page.insert_text(
                fitz.Point(42, 78),
                spec.get("heading", title),
                fontsize=20,
                fontname="zh",
                color=(0.059, 0.090, 0.165),
            )
            page.insert_text(
                fitz.Point(455, 42),
                f"第 {idx + 1} 页 / 共 {total} 页",
                fontsize=10.5,
                fontname="zh",
                color=(0.392, 0.455, 0.545),
            )

            # Body paragraphs
            y = 142.0
            for para in spec.get("paragraphs", []):
                page.insert_text(
                    fitz.Point(42, y),
                    para,
                    fontsize=12,
                    fontname="zh",
                    color=(0.200, 0.255, 0.333),
                )
                y += 26.0

            # Optional table
            table_rows = spec.get("table")
            if table_rows:
                y += 12.0
                col_w = (595.28 - 84.0) / len(table_rows[0])
                row_h = 28.0
                for r_idx, row in enumerate(table_rows):
                    bg = (0.118, 0.161, 0.231) if r_idx == 0 else ((1, 1, 1) if r_idx % 2 == 1 else (0.973, 0.980, 0.988))
                    fg = (1, 1, 1) if r_idx == 0 else (0.059, 0.090, 0.165)
                    rect = fitz.Rect(42, y, 595.28 - 42, y + row_h)
                    page.draw_rect(rect, color=(0.886, 0.910, 0.941), fill=bg, width=0.6)
                    for c_idx, val in enumerate(row):
                        page.insert_text(
                            fitz.Point(50 + c_idx * col_w, y + 18),
                            str(val),
                            fontsize=10.5,
                            fontname="zh",
                            color=fg,
                        )
                    y += row_h

            # Footer
            page.draw_line(fitz.Point(42, 792), fitz.Point(553, 792), color=(0.886, 0.910, 0.941), width=0.8)
            page.insert_text(
                fitz.Point(42, 814),
                "极速离线办公箱 · 100% 本地生成的中文测试文档（纯矢量汉字，可搜索提取）",
                fontsize=9.5,
                fontname="zh",
                color=(0.580, 0.639, 0.722),
            )

        if metadata:
            doc.set_metadata(metadata)
        try:
            doc.subset_fonts()
        except Exception:
            pass
        doc.save(str(out_path), garbage=4, deflate=True)
    finally:
        doc.close()
    return out_path


def _create_sample_image(out_path: Path, title: str, lines: List[str], accent_hex: str = "#2563EB") -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    font_path = find_chinese_font()
    img = Image.new("RGB", (1200, 840), "#F1F5F9")
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([48, 48, 1152, 792], radius=22, fill="#FFFFFF", outline="#CBD5E1", width=2)
    draw.rectangle([48, 48, 1152, 68], fill=accent_hex)

    f_title = ImageFont.truetype(font_path, 42) if font_path else ImageFont.load_default()
    f_body = ImageFont.truetype(font_path, 28) if font_path else ImageFont.load_default()
    f_foot = ImageFont.truetype(font_path, 20) if font_path else ImageFont.load_default()

    draw.text((100, 116), title, fill="#0F172A", font=f_title)
    draw.line([(100, 186), (1100, 186)], fill="#E2E8F0", width=2)

    y = 240
    for line in lines:
        draw.ellipse([104, y + 10, 120, y + 26], fill=accent_hex)
        draw.text((140, y), line, fill="#1E293B", font=f_body)
        y += 88

    draw.text((100, 720), "极速离线办公箱 · 示例图片素材（用于图片批量合成 A4 PDF）", fill="#64748B", font=f_foot)
    img.save(str(out_path), format="PNG")
    return out_path


def _create_excel(out_path: Path, sheets_spec: List[Dict]) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for spec in sheets_spec:
        ws = wb.create_sheet(spec["name"])
        ws.append(spec["headers"])
        for row in spec["rows"]:
            ws.append(row)
        fill = PatternFill("solid", fgColor="1E3A8A")
        font = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFFF")
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center")
    wb.save(str(out_path))
    return out_path


def generate_all_samples(target_dir: str | Path) -> Dict[str, Path]:
    root = Path(target_dir)
    pdf_dir = root / "PDF示例"
    img_dir = root / "图片示例"
    xls_dir = root / "Excel示例"

    paths: Dict[str, Path] = {}

    # 1. Sample PDFs (real Chinese vector text + metadata)
    paths["pdf_report"] = _create_chinese_pdf(
        pdf_dir / "01_2026Q1财务运营报告.pdf",
        "2026年第一季度财务运营报告",
        [
            {
                "badge": "财务中心 · 内部机密",
                "heading": "2026 年第一季度财务运营摘要",
                "paragraphs": [
                    "本季度全国总营收 1,286.40 万元，同比增长 24.6%，回款率达到 96.8%。",
                    "全面切换「极速离线办公箱」后，年度办公软件订阅费用节省超过 62%。",
                ],
                "table": [
                    ["所属大区", "签约合同数", "季度营收(万元)", "同比增长"],
                    ["华东大区", "48", "492.50", "+28.4%"],
                    ["华北大区", "35", "341.20", "+21.0%"],
                    ["华南大区", "32", "289.70", "+25.1%"],
                    ["西南大区", "19", "163.00", "+19.8%"],
                ],
            },
            {
                "badge": "财务中心 · 风险提示",
                "heading": "应收账款核对与隐私安全要求",
                "paragraphs": [
                    "所有财务报表与合同扫描件必须在本地离线环境处理，严禁上传第三方网盘。",
                    "请在对外发送 PDF 前使用「元数据清理」清除作者与软件痕迹，并加盖斜向水印。",
                ],
            },
        ],
        metadata={
            "title": "2026Q1财务运营报告(内部版)",
            "author": "张敏(财务总监)",
            "subject": "季度财务核心经营指标",
            "keywords": "财务报告,机密,2026Q1",
            "creator": "WPS Office 2025 专业版",
            "producer": "Internal PDF Builder",
        },
    )

    paths["pdf_appendix"] = _create_chinese_pdf(
        pdf_dir / "02_华东大区客户验收清单.pdf",
        "华东大区客户验收清单",
        [
            {
                "badge": "销售中心 · 华东大区",
                "heading": "华东大区重点项目交付明细",
                "accent": (0.020, 0.588, 0.412),
                "paragraphs": [
                    "以下重点项目均已于第一季度完成验收并归档，可直接合并至季度总报告末尾。",
                ],
                "table": [
                    ["客户名称", "项目经理", "合同金额(元)", "验收结论"],
                    ["申城智造有限公司", "陈思远", "286,000", "验收通过"],
                    ["浦江医疗器械", "周雨欣", "452,000", "验收通过"],
                    ["西湖云算科技", "林俊杰", "364,000", "验收通过"],
                ],
            },
            {
                "badge": "法务交付 · 签字确认",
                "heading": "项目阶段验收签字确认页",
                "accent": (0.020, 0.588, 0.412),
                "paragraphs": [
                    "甲方代表签字：__________________    日期：2026年3月31日",
                    "乙方代表签字：__________________    日期：2026年3月31日",
                ],
            },
        ],
        metadata={"title": "华东大区验收清单", "author": "陈思远", "creator": "Microsoft Word"},
    )

    paths["pdf_multipage"] = _create_chinese_pdf(
        pdf_dir / "03_2026企业运营白皮书_6页.pdf",
        "2026企业运营白皮书",
        [
            {
                "badge": f"年度白皮书 · 第 {i} 章",
                "heading": f"第 {i} 章：本地离线高效办公实践（第 {i} 页）",
                "paragraphs": [
                    f"这是 6 页中文测试文档的第 {i} 页，用于验证 PDF 拆分、提取、水印和转 PNG 功能。",
                    "所有汉字均通过系统微软雅黑矢量嵌入，拆分或合并后无乱码、无缺字。",
                ],
            }
            for i in range(1, 7)
        ],
        metadata={"title": "2026企业运营白皮书", "author": "战略研究部·林晓", "creator": "Adobe InDesign"},
    )

    # 2. Sample Images
    paths["img_1"] = _create_sample_image(
        img_dir / "01_差旅报销凭证.png",
        "差旅电子行程单与报销凭证",
        ["报销人：赵磊（研发中心）", "行程：上海虹桥 → 北京南站（G12次）", "金额合计：¥ 1,286.00 元", "审批状态：已复核通过"],
        "#2563EB",
    )
    paths["img_2"] = _create_sample_image(
        img_dir / "02_项目进度看板.png",
        "Q2 产品交付里程碑看板",
        ["离线 PDF 引擎：100% 完成", "Excel 智能对账报表：100% 完成", "Windows 独立桌面版：已通过验收"],
        "#059669",
    )

    # 3. Sample Excels (Merge, Split-by-Column, Two-Table Reconciliation)
    paths["excel_merge_1"] = _create_excel(
        xls_dir / "合并示例_华东区销售.xlsx",
        [
            {
                "name": "上海分部",
                "headers": ["订单号", "成交日期", "销售员", "客户名称", "实付金额"],
                "rows": [
                    ["SO-20260301", "2026-03-02", "陈思远", "申城智造有限公司", 28600],
                    ["SO-20260302", "2026-03-05", "周雨欣", "浦江医疗器械", 45200],
                ],
            },
            {
                "name": "杭州分部",
                "headers": ["订单号", "成交日期", "销售员", "客户名称", " 实付金额 "],
                "rows": [
                    ["SO-20260303", "2026-03-11", "林俊杰", "西湖云算科技", 36400],
                ],
            },
        ],
    )
    paths["excel_merge_2"] = _create_excel(
        xls_dir / "合并示例_华北区销售.xlsx",
        [
            {
                "name": "北京分部",
                "headers": ["订单号", "成交日期", "客户名称", "销售员", "实付金额", "备注"],
                "rows": [
                    ["SO-20260304", "2026-03-04", "中关村科创园", "王博", 58000, "已开专票"],
                    ["SO-20260305", "2026-03-09", "燕京新能源", "赵雪", 31500, "首付80%"],
                ],
            }
        ],
    )
    paths["excel_merge_3"] = _create_excel(
        xls_dir / "合并示例_华南区销售.xlsx",
        [
            {
                "name": "广深分部",
                "headers": ["订单号", "成交日期", "销售员", "客户名称", "实付金额"],
                "rows": [
                    ["SO-20260306", "2026-03-06", "黄文轩", "大湾区跨境电商", 39200],
                    ["SO-20260307", "2026-03-14", "梁诗涵", "鹏城精密电子", 64800],
                ],
            }
        ],
    )

    paths["excel_split"] = _create_excel(
        xls_dir / "拆分示例_2026Q1全国销售总表.xlsx",
        [
            {
                "name": "全国销售明细",
                "headers": ["订单号", "成交日期", "所属区域", "销售员", "客户名称", "产品品类", "数量", "成交金额"],
                "rows": [
                    ["ORD-1001", "2026-03-01", "华东大区", "陈思远", "申城智造", "企业软件", 12, 28600],
                    ["ORD-1002", "2026-03-02", "华东大区", "周雨欣", "浦江医疗", "数据分析", 8, 45200],
                    ["ORD-1003", "2026-03-04", "华东大区", "林俊杰", "西湖云算", "安全套件", 15, 36400],
                    ["ORD-1004", "2026-03-03", "华北大区", "王博", "中关村科创", "安全套件", 20, 58000],
                    ["ORD-1005", "2026-03-07", "华北大区", "赵雪", "燕京新能源", "数据分析", 9, 31500],
                    ["ORD-1006", "2026-03-11", "华北大区", "王博", "渤海航运", "企业软件", 14, 41900],
                    ["ORD-1007", "2026-03-05", "华南大区", "黄文轩", "大湾区电商", "数据分析", 11, 39200],
                    ["ORD-1008", "2026-03-09", "华南大区", "梁诗涵", "鹏城精密", "安全套件", 18, 64800],
                    ["ORD-1009", "2026-03-10", "西南大区", "刘阳", "天府软件园", "企业软件", 8, 26800],
                    ["ORD-1010", "2026-03-14", "西南大区", "唐欣", "山城机电", "数据分析", 6, 21400],
                ],
            }
        ],
    )

    paths["excel_rec_a"] = _create_excel(
        xls_dir / "对账示例_表A_ERP订单账单.xlsx",
        [
            {
                "name": "ERP账单",
                "headers": ["订单号", "客户名称", "所属部门", "应收金额", "开票状态"],
                "rows": [
                    ["DD-20260301", "申城智造有限公司", "华东大区", 28600, "已开票"],
                    ["DD-20260302", "浦江医疗器械", "华东大区", 45200, "已开票"],
                    ["DD-20260303", "中关村科创园", "华北大区", 58000, "已开票"],
                    ["DD-20260304", "西湖云算科技", "华东大区", 36400, "已开票"],
                    ["DD-20260305", "大湾区跨境电商", "华南大区", 39200, "已开票"],
                    ["DD-20260306", "天府软件园", "西南大区", 26800, "待开票"],
                    ["DD-20260307", "山城机电制造", "西南大区", 21400, "已开票"],
                    ["DD-20260308", "钱塘新材料", "华东大区", 22100, "待开票"],
                    ["DD-20260302", "浦江医疗器械", "华东大区", 45200, "已开票"],
                ],
            }
        ],
    )
    paths["excel_rec_b"] = _create_excel(
        xls_dir / "对账示例_表B_银行回款流水.xlsx",
        [
            {
                "name": "银行流水",
                "headers": ["订单号", "客户名称", "所属部门", "应收金额", "开票状态"],
                "rows": [
                    ["DD-20260301", "申城智造有限公司", "华东大区", 28600, "已开票"],
                    ["DD-20260302", "浦江医疗器械", "华东大区", 45200, "已开票"],
                    ["DD-20260303", "中关村科创园", "华北大区", 57200, "已开票"],
                    ["DD-20260304", "西湖云算科技", "华东大区", 36400, "已开票"],
                    ["DD-20260305", "大湾区跨境电商", "华南大区", 39850, "已开票"],
                    ["DD-20260307", "山城机电制造", "西南大区", 21400, "已冲红"],
                    ["DD-20260309", "未知打款客户(待认领)", "未分配", 15000, "未开票"],
                    ["DD-20260310", "珠江文创传媒(预付款)", "华南大区", 17500, "未开票"],
                ],
            }
        ],
    )

    return paths


if __name__ == "__main__":
    import sys
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("samples")
    res = generate_all_samples(out)
    print(f"Generated {len(res)} sample files into {out.resolve()}")
