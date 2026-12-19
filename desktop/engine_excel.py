# -*- coding: utf-8 -*-
"""
极速离线办公箱 — Desktop Excel Engine (100% Local, Powered by openpyxl + xlrd + csv)
"""
from __future__ import annotations

import csv
import json
import re
import zipfile
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import xlrd
except ImportError:
    xlrd = None

FONT_NAME = "Microsoft YaHei"

THIN_BORDER = Border(
    left=Side(style="thin", color="E2E8F0"),
    right=Side(style="thin", color="E2E8F0"),
    top=Side(style="thin", color="E2E8F0"),
    bottom=Side(style="thin", color="E2E8F0"),
)


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(name or "output"))
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned[:120] or "output"


def normalize_header(raw: Any) -> str:
    if raw is None:
        return ""
    s = str(raw)
    s = s.replace("\u3000", " ").replace("\u00a0", " ")
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def calc_display_width(val: Any) -> float:
    if val is None:
        return 0.0
    s = str(val)
    w = 0.0
    for ch in s:
        w += 2.15 if ord(ch) > 255 else 1.05
    return w


def parse_numeric(val: Any) -> Optional[float]:
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    cleaned = re.sub(r"[¥￥$,，\s]", "", s)
    if not re.fullmatch(r"[-+]?(\d+\.?\d*|\.\d+)", cleaned):
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def style_worksheet(ws, header_hex: str = "1E3A8A") -> None:
    header_fill = PatternFill(start_color=header_hex, end_color=header_hex, fill_type="solid")
    header_font = Font(name=FONT_NAME, size=10.5, bold=True, color="FFFFFF")
    ws.row_dimensions[1].height = 28

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(vertical="center", horizontal="center")
        cell.border = THIN_BORDER

    for r_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[r_idx].height = 22
        for cell in ws[r_idx]:
            if not cell.font or cell.font.name != FONT_NAME:
                cell.font = Font(name=FONT_NAME, size=10, color="0F172A")
            if not cell.alignment or not cell.alignment.vertical:
                horiz = "right" if isinstance(cell.value, (int, float)) else "left"
                cell.alignment = Alignment(vertical="center", horizontal=horiz)
            cell.border = THIN_BORDER

    ws.freeze_panes = "A2"
    if ws.max_column >= 1 and ws.max_row >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 11.0
        for r_idx in range(1, ws.max_row + 1):
            v = ws.cell(row=r_idx, column=col_idx).value
            w = calc_display_width(v) + 4.0
            if w > max_len:
                max_len = w
        ws.column_dimensions[col_letter].width = min(46, max(11, int(max_len + 0.5)))


def _decode_csv_text(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def _matrix_to_sheet(name: str, matrix: List[List[Any]]) -> Optional[Dict]:
    if not matrix:
        return None
    header_idx = 0
    while header_idx < len(matrix) and all(str(c if c is not None else "").strip() == "" for c in matrix[header_idx]):
        header_idx += 1
    if header_idx >= len(matrix):
        return None

    raw_headers = [
        (str(h).strip() if h is not None and str(h).strip() != "" else f"未命名列{i + 1}")
        for i, h in enumerate(matrix[header_idx])
    ]
    seen: Dict[str, int] = {}
    headers: List[str] = []
    for h in raw_headers:
        cnt = seen.get(h, 0)
        seen[h] = cnt + 1
        headers.append(h if cnt == 0 else f"{h}_{cnt + 1}")

    rows: List[Dict[str, Any]] = []
    for r in matrix[header_idx + 1 :]:
        if not r or all(str(c if c is not None else "").strip() == "" for c in r):
            continue
        row_obj: Dict[str, Any] = {}
        for i, h in enumerate(headers):
            val = r[i] if i < len(r) else ""
            row_obj[h] = "" if val is None else val
        rows.append(row_obj)

    return {"name": name, "headers": headers, "rows": rows}


def read_spreadsheet(path: str | Path) -> Dict:
    p = Path(path)
    ext = p.suffix.lower()
    sheets: List[Dict] = []

    if ext == ".csv":
        text = _decode_csv_text(p.read_bytes())
        reader = csv.reader(text.splitlines())
        matrix = [row for row in reader]
        sh = _matrix_to_sheet(p.stem[:30] or "CSV", matrix)
        if sh:
            sheets.append(sh)
    elif ext == ".xls":
        if xlrd is None:
            raise RuntimeError("读取旧版 .xls 文件需要 xlrd 库支持")
        book = xlrd.open_workbook(str(p))
        for s_idx in range(book.nsheets):
            ws = book.sheet_by_index(s_idx)
            matrix = [[ws.cell_value(r, c) for c in range(ws.ncols)] for r in range(ws.nrows)]
            sh = _matrix_to_sheet(ws.name, matrix)
            if sh:
                sheets.append(sh)
    else:
        wb = openpyxl.load_workbook(str(p), data_only=True, read_only=True)
        try:
            for name in wb.sheetnames:
                ws = wb[name]
                matrix = [list(row) for row in ws.iter_rows(values_only=True)]
                sh = _matrix_to_sheet(name, matrix)
                if sh:
                    sheets.append(sh)
        finally:
            wb.close()

    return {
        "path": str(p),
        "filename": p.name,
        "sheets": sheets,
        "total_rows": sum(len(s["rows"]) for s in sheets),
    }


def merge_workbooks(
    file_paths: Sequence[str | Path],
    output_path: str | Path,
    include_all_sheets: bool = True,
    add_source_file: bool = True,
    add_source_sheet: bool = True,
    normalize_headers_opt: bool = True,
    deduplicate_rows: bool = False,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    if not file_paths:
        raise ValueError("请至少选择一个 Excel / CSV 文件")

    master_cols: List[str] = []
    col_set = set()

    def add_col(c: str) -> None:
        if c and c not in col_set:
            col_set.add(c)
            master_cols.append(c)

    if add_source_file:
        add_col("来源文件名")
    if add_source_sheet:
        add_col("来源工作表")

    merged_rows: List[Dict[str, Any]] = []
    seen_fingerprints = set()
    stats: List[Dict] = []
    total_sheets = 0

    for idx, fp in enumerate(file_paths):
        p = Path(fp)
        if progress_cb:
            progress_cb(int(((idx + 0.5) / len(file_paths)) * 75), f"正在读取: {p.name}")
        parsed = read_spreadsheet(p)
        target_sheets = parsed["sheets"] if include_all_sheets else parsed["sheets"][:1]
        file_rows = 0

        for sh in target_sheets:
            total_sheets += 1
            header_map = [
                (orig, normalize_header(orig) if normalize_headers_opt else orig)
                for orig in sh["headers"]
            ]
            for _, norm in header_map:
                add_col(norm)

            for row in sh["rows"]:
                out: Dict[str, Any] = {}
                if add_source_file:
                    out["来源文件名"] = parsed["filename"]
                if add_source_sheet:
                    out["来源工作表"] = sh["name"]
                for orig, norm in header_map:
                    if not norm:
                        continue
                    if norm not in out or out[norm] == "":
                        out[norm] = row.get(orig, "")

                if deduplicate_rows:
                    fp_key = json.dumps(
                        [out.get(c, "") for c in master_cols if c not in ("来源文件名", "来源工作表")],
                        ensure_ascii=False,
                        default=str,
                    )
                    if fp_key in seen_fingerprints:
                        continue
                    seen_fingerprints.add(fp_key)

                merged_rows.append(out)
                file_rows += 1

        stats.append({"filename": parsed["filename"], "sheets": len(target_sheets), "rows": file_rows})

    if not merged_rows:
        raise ValueError("所选文件中未读取到有效数据行")

    if progress_cb:
        progress_cb(85, "正在写入格式化汇总 .xlsx...")

    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "合并总表"
    ws.append(master_cols)

    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    for r_i, row_obj in enumerate(merged_rows):
        ws.append([row_obj.get(c, "") for c in master_cols])
        if r_i % 2 == 1:
            for cell in ws[r_i + 2]:
                cell.fill = zebra_fill
    style_worksheet(ws, "1E3A8A")

    ws_sum = wb.create_sheet("合并来源统计")
    ws_sum.append(["来源文件名", "合并工作表数", "提取数据行数"])
    for st in stats:
        ws_sum.append([st["filename"], st["sheets"], st["rows"]])
    ws_sum.append(["合计", total_sheets, len(merged_rows)])
    style_worksheet(ws_sum, "065F46")
    tot_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    tot_font = Font(name=FONT_NAME, size=10.5, bold=True, color="065F46")
    for cell in ws_sum[ws_sum.max_row]:
        cell.fill = tot_fill
        cell.font = tot_font

    wb.save(str(out_p))
    if progress_cb:
        progress_cb(100, "多表智能合并完成")

    return {
        "output_path": str(out_p),
        "headers": master_cols,
        "total_rows": len(merged_rows),
        "total_sheets": total_sheets,
        "source_count": len(file_paths),
        "stats": stats,
    }


def split_workbook_by_column(
    input_path: str | Path,
    output_dir: str | Path,
    column_name: str,
    sheet_name: Optional[str] = None,
    name_pattern: str = "prefix",
    add_summary_row: bool = True,
    zip_path: Optional[str | Path] = None,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    parsed = read_spreadsheet(input_path)
    if not parsed["sheets"]:
        raise ValueError("工作簿中没有有效数据工作表")

    target_sheet = None
    if sheet_name:
        for sh in parsed["sheets"]:
            if sh["name"] == sheet_name:
                target_sheet = sh
                break
    if target_sheet is None:
        target_sheet = parsed["sheets"][0]

    if column_name not in target_sheet["headers"]:
        raise ValueError(f'列 "{column_name}" 不存在于工作表 "{target_sheet["name"]}" 中')

    groups: Dict[str, List[Dict[str, Any]]] = {}
    for row in target_sheet["rows"]:
        key = str(row.get(column_name, "")).strip() or "未分类"
        groups.setdefault(key, []).append(row)

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    base = sanitize_filename(Path(input_path).stem)

    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    sum_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    sum_font = Font(name=FONT_NAME, size=10, bold=True, color="065F46")

    created_files: List[Dict] = []
    sorted_groups = sorted(groups.items(), key=lambda kv: -len(kv[1]))

    for idx, (grp_key, rows) in enumerate(sorted_groups):
        if progress_cb:
            progress_cb(int(((idx + 0.5) / len(sorted_groups)) * 90), f"正在生成: {grp_key}")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sanitize_filename(grp_key)[:30] or "Sheet1"
        headers = target_sheet["headers"]
        ws.append(headers)

        for r_i, row_obj in enumerate(rows):
            ws.append([row_obj.get(h, "") for h in headers])
            if r_i % 2 == 1:
                for cell in ws[r_i + 2]:
                    cell.fill = zebra_fill

        if add_summary_row and rows:
            sum_vals: List[Any] = []
            for h_idx, h in enumerate(headers):
                if h_idx == 0:
                    sum_vals.append(f"合计 ({len(rows)} 条)")
                elif re.search(r"号|编号|电话|手机|日期|时间|编码|ID", h, re.IGNORECASE):
                    sum_vals.append("")
                else:
                    nums = [parse_numeric(r.get(h)) for r in rows]
                    valid_nums = [n for n in nums if n is not None]
                    if valid_nums and len(valid_nums) >= len(rows) * 0.7:
                        sum_vals.append(round(sum(valid_nums), 2))
                    else:
                        sum_vals.append("")
            ws.append(sum_vals)
            for cell in ws[ws.max_row]:
                cell.fill = sum_fill
                cell.font = sum_font

        style_worksheet(ws, "065F46")
        safe_grp = sanitize_filename(grp_key)
        out_name = f"{safe_grp}.xlsx" if name_pattern == "groupOnly" else f"{base}_{safe_grp}.xlsx"
        out_file = out_dir / out_name
        wb.save(str(out_file))
        created_files.append({
            "group_key": grp_key,
            "name": out_name,
            "path": str(out_file),
            "row_count": len(rows),
            "size": out_file.stat().st_size,
        })

    final_zip = None
    if zip_path:
        zp = Path(zip_path)
        zp.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(str(zp), "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for f in created_files:
                zf.write(f["path"], arcname=f["name"])
        final_zip = str(zp)

    if progress_cb:
        progress_cb(100, "按列拆分完成")

    return {
        "total_groups": len(created_files),
        "total_rows": len(target_sheet["rows"]),
        "files": created_files,
        "zip_path": final_zip,
    }


def reconcile_tables(
    path_a: str | Path,
    path_b: str | Path,
    output_path: str | Path,
    key_col_a: str,
    key_col_b: Optional[str] = None,
    compare_cols: Optional[Sequence[str]] = None,
    sheet_a: Optional[str] = None,
    sheet_b: Optional[str] = None,
    ignore_case_spaces: bool = True,
    tolerance: float = 0.0,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    parsed_a = read_spreadsheet(path_a)
    parsed_b = read_spreadsheet(path_b)
    if not parsed_a["sheets"] or not parsed_b["sheets"]:
        raise ValueError("表 A 或表 B 中未找到有效工作表")

    s_a = next((s for s in parsed_a["sheets"] if s["name"] == sheet_a), parsed_a["sheets"][0])
    s_b = next((s for s in parsed_b["sheets"] if s["name"] == sheet_b), parsed_b["sheets"][0])
    k_b = key_col_b or key_col_a

    if key_col_a not in s_a["headers"]:
        raise ValueError(f'表 A 中不存在主键列 "{key_col_a}"')
    if k_b not in s_b["headers"]:
        raise ValueError(f'表 B 中不存在主键列 "{k_b}"')

    if progress_cb:
        progress_cb(20, "正在构建主键索引并检测表内重复键...")

    def norm_key(val: Any) -> str:
        s = str(val if val is not None else "").strip()
        return re.sub(r"\s+", "", s).lower() if ignore_case_spaces else s

    def index_sheet(sheet: Dict, kcol: str, label: str):
        idx_map: Dict[str, Dict] = {}
        dups: List[Dict] = []
        for i, row in enumerate(sheet["rows"]):
            raw = str(row.get(kcol, "")).strip()
            nk = norm_key(raw)
            if not nk:
                continue
            if nk in idx_map:
                idx_map[nk]["rows"].append(i + 2)
            else:
                idx_map[nk] = {"raw": raw, "row": row, "rows": [i + 2]}
        for entry in idx_map.values():
            if len(entry["rows"]) > 1:
                dups.append({
                    "table": label,
                    "key": entry["raw"],
                    "count": len(entry["rows"]),
                    "rows": ", ".join(str(x) for x in entry["rows"]),
                })
        return idx_map, dups

    map_a, dups_a = index_sheet(s_a, key_col_a, parsed_a["filename"])
    map_b, dups_b = index_sheet(s_b, k_b, parsed_b["filename"])

    if compare_cols:
        eff_cols = [c for c in compare_cols if c in s_a["headers"] and c in s_b["headers"]]
    else:
        eff_cols = [h for h in s_a["headers"] if h != key_col_a and h in s_b["headers"]]

    all_keys = list(map_a.keys()) + [k for k in map_b.keys() if k not in map_a]
    tol = max(0.0, float(tolerance))

    if progress_cb:
        progress_cb(50, "正在逐行比对字段差异...")

    records: List[Dict] = []
    col_totals = {c: {"is_num": False, "sum_a": 0.0, "sum_b": 0.0} for c in eff_cols}
    c_match = c_diff = c_only_a = c_only_b = 0

    for k in all_keys:
        ea = map_a.get(k)
        eb = map_b.get(k)
        disp_key = ea["raw"] if ea else eb["raw"]

        if ea and not eb:
            c_only_a += 1
            col_data = []
            for c in eff_cols:
                va = ea["row"].get(c, "")
                na = parse_numeric(va)
                if na is not None:
                    col_totals[c]["is_num"] = True
                    col_totals[c]["sum_a"] += na
                col_data.append({"label": c, "val_a": va, "val_b": "", "diff": -na if na is not None else "", "changed": False})
            records.append({"status": "仅表A有", "code": "only-a", "key": disp_key, "note": f"仅存在于 {parsed_a['filename']}", "cols": col_data})
        elif eb and not ea:
            c_only_b += 1
            col_data = []
            for c in eff_cols:
                vb = eb["row"].get(c, "")
                nb = parse_numeric(vb)
                if nb is not None:
                    col_totals[c]["is_num"] = True
                    col_totals[c]["sum_b"] += nb
                col_data.append({"label": c, "val_a": "", "val_b": vb, "diff": nb if nb is not None else "", "changed": False})
            records.append({"status": "仅表B有", "code": "only-b", "key": disp_key, "note": f"仅存在于 {parsed_b['filename']}", "cols": col_data})
        else:
            diffs = []
            col_data = []
            for c in eff_cols:
                va = ea["row"].get(c, "")
                vb = eb["row"].get(c, "")
                na = parse_numeric(va)
                nb = parse_numeric(vb)
                changed = False
                diff_val: Any = ""
                if na is not None and nb is not None:
                    col_totals[c]["is_num"] = True
                    col_totals[c]["sum_a"] += na
                    col_totals[c]["sum_b"] += nb
                    delta = round(nb - na, 4)
                    diff_val = delta
                    if abs(delta) > tol:
                        changed = True
                        sign = "+" if delta > 0 else ""
                        diffs.append(f"{c}: {na} → {nb} (差额 {sign}{delta})")
                else:
                    if na is not None:
                        col_totals[c]["is_num"] = True
                        col_totals[c]["sum_a"] += na
                    if nb is not None:
                        col_totals[c]["is_num"] = True
                        col_totals[c]["sum_b"] += nb
                    sa = str(va).strip().lower() if ignore_case_spaces else str(va).strip()
                    sb = str(vb).strip().lower() if ignore_case_spaces else str(vb).strip()
                    if sa != sb:
                        changed = True
                        diff_val = "文本不一致"
                        diffs.append(f'{c}: "{va}" → "{vb}"')
                col_data.append({"label": c, "val_a": va, "val_b": vb, "diff": diff_val, "changed": changed})

            if diffs:
                c_diff += 1
                records.append({"status": "数值有差异", "code": "diff", "key": disp_key, "note": "；".join(diffs), "cols": col_data})
            else:
                c_match += 1
                records.append({"status": "完全一致", "code": "match", "key": disp_key, "note": "各项核对一致", "cols": col_data})

    rank = {"diff": 0, "only-a": 1, "only-b": 2, "match": 3}
    records.sort(key=lambda r: rank[r["code"]])
    dup_records = dups_a + dups_b
    key_label = key_col_a if key_col_a == k_b else f"{key_col_a} ↔ {k_b}"

    if progress_cb:
        progress_cb(78, "正在生成四色标注对账 .xlsx 报表...")

    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    # Sheet 1: Summary
    ws_sum = wb.active
    ws_sum.title = "对账汇总"
    ws_sum.append(["核对项目", "数值 / 说明"])
    ws_sum.append(["表 A (基准表)", parsed_a["filename"]])
    ws_sum.append(["表 B (核对表)", parsed_b["filename"]])
    ws_sum.append(["对账主键列", key_label])
    ws_sum.append(["表 A 总行数", len(s_a["rows"])])
    ws_sum.append(["表 B 总行数", len(s_b["rows"])])
    ws_sum.append(["完全一致 (条)", c_match])
    ws_sum.append(["数值/内容有差异 (条)", c_diff])
    ws_sum.append(["仅表 A 有 (条)", c_only_a])
    ws_sum.append(["仅表 B 有 (条)", c_only_b])
    ws_sum.append(["表内重复主键 (组)", len(dup_records)])
    for c, info in col_totals.items():
        if info["is_num"]:
            net = round(info["sum_b"] - info["sum_a"], 2)
            sign = "+" if net >= 0 else ""
            ws_sum.append([f"【{c}】表A合计 / 表B合计 / 净差额", f"{round(info['sum_a'], 2)} / {round(info['sum_b'], 2)} / {sign}{net}"])
    style_worksheet(ws_sum, "1E3A8A")
    sum_colors = {
        7: ("ECFDF5", "065F46"),
        8: ("FFFBEB", "B45309"),
        9: ("EFF6FF", "1D4ED8"),
        10: ("FEF2F2", "B91C1C"),
    }
    for r_idx, (bg, fg) in sum_colors.items():
        fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
        font = Font(name=FONT_NAME, size=10.5, bold=True, color=fg)
        for cell in ws_sum[r_idx]:
            cell.fill = fill
            cell.font = font

    # Detail sheets
    detail_headers = ["对账状态", f"主键({key_label})", "差异说明"]
    for c in eff_cols:
        detail_headers.extend([f"{c}(表A)", f"{c}(表B)", f"{c}(差额)"])

    row_styles = {
        "match": (PatternFill("solid", fgColor="ECFDF5"), "065F46"),
        "diff": (PatternFill("solid", fgColor="FFFBEB"), "B45309"),
        "only-a": (PatternFill("solid", fgColor="EFF6FF"), "1D4ED8"),
        "only-b": (PatternFill("solid", fgColor="FEF2F2"), "B91C1C"),
    }
    diff_cell_fill = PatternFill("solid", fgColor="FDE68A")
    diff_cell_font = Font(name=FONT_NAME, size=10, bold=True, color="B91C1C")

    def build_detail_sheet(title: str, subset: List[Dict]) -> None:
        ws = wb.create_sheet(title)
        ws.append(detail_headers)
        for rec in subset:
            vals = [rec["status"], rec["key"], rec["note"]]
            for cd in rec["cols"]:
                vals.extend([cd["val_a"], cd["val_b"], cd["diff"]])
            ws.append(vals)
            cur_row = ws.max_row
            bg_fill, fg_hex = row_styles[rec["code"]]
            for col_i in range(1, len(vals) + 1):
                cell = ws.cell(row=cur_row, column=col_i)
                cell.fill = bg_fill
                cell.font = Font(name=FONT_NAME, size=10, bold=(col_i == 1), color=(fg_hex if col_i == 1 else "0F172A"))
            for c_idx, cd in enumerate(rec["cols"]):
                if cd["changed"]:
                    base_col = 4 + c_idx * 3
                    for col_i in (base_col, base_col + 1, base_col + 2):
                        cell = ws.cell(row=cur_row, column=col_i)
                        cell.fill = diff_cell_fill
                        cell.font = diff_cell_font
        style_worksheet(ws, "1E3A8A")

    build_detail_sheet("对账明细(全量标注)", records)
    build_detail_sheet("仅差异与异常项", [r for r in records if r["code"] != "match"])

    if dup_records:
        ws_dup = wb.create_sheet("表内重复主键")
        ws_dup.append(["所属表格", "重复主键值", "出现次数", "所在行号"])
        dup_fill = PatternFill("solid", fgColor="FFF1F2")
        dup_font = Font(name=FONT_NAME, size=10, color="9F1239")
        for d in dup_records:
            ws_dup.append([d["table"], d["key"], d["count"], d["rows"]])
            for cell in ws_dup[ws_dup.max_row]:
                cell.fill = dup_fill
                cell.font = dup_font
        style_worksheet(ws_dup, "BE123C")

    wb.save(str(out_p))
    if progress_cb:
        progress_cb(100, "两表对账完成")

    return {
        "output_path": str(out_p),
        "summary": {
            "total_a": len(s_a["rows"]),
            "total_b": len(s_b["rows"]),
            "total_unique_keys": len(all_keys),
            "match": c_match,
            "diff": c_diff,
            "only_a": c_only_a,
            "only_b": c_only_b,
            "dup_a": len(dups_a),
            "dup_b": len(dups_b),
        },
        "dup_records": dup_records,
    }
