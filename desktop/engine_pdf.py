# -*- coding: utf-8 -*-
"""
极速离线办公箱 — Desktop PDF Engine (100% Local, Powered by PyMuPDF + Pillow)
"""
from __future__ import annotations

import io
import math
import os
import re
import zipfile
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence, Tuple

import fitz  # PyMuPDF
from PIL import Image

A4_W = 595.28
A4_H = 841.89
MM_TO_PT = 72.0 / 25.4


def find_chinese_font() -> Optional[str]:
    """Locate a crisp system Chinese TTF/TTC font on Windows/macOS/Linux."""
    candidates = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\Dengb.ttf",
        r"C:\Windows\Fonts\NotoSansSC-VF.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(name or "output"))
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned[:120] or "output"


def parse_page_range(range_str: str, total_pages: int) -> List[int]:
    """Parse human page ranges like '1-3, 5' into 0-based page indices."""
    s = (range_str or "").strip()
    if not s or re.fullmatch(r"(all|全部|\*)", s, re.IGNORECASE):
        return list(range(total_pages))

    normalized = re.sub(r"[，、]", ",", s)
    normalized = re.sub(r"[—–~至到]", "-", normalized)
    tokens = [t.strip() for t in normalized.split(",") if t.strip()]
    indices: List[int] = []

    for tok in tokens:
        if "-" in tok:
            parts = [p.strip() for p in tok.split("-")]
            if len(parts) != 2:
                raise ValueError(f'页码范围格式无效: "{tok}"（示例: 1-3, 5）')
            start = 1 if parts[0] == "" else int(parts[0])
            end = total_pages if parts[1] == "" else int(parts[1])
            if start < 1 or end < 1 or start > total_pages or end > total_pages:
                raise ValueError(f'页码超出总页数 ({total_pages} 页): "{tok}"')
            step = 1 if start <= end else -1
            for p in range(start, end + step, step):
                indices.append(p - 1)
        else:
            p = int(tok)
            if p < 1 or p > total_pages:
                raise ValueError(f'页码 "{tok}" 超出范围 (1-{total_pages})')
            indices.append(p - 1)

    if not indices:
        raise ValueError("未解析到有效页码")
    return indices


def inspect_pdf(path: str | Path) -> Dict:
    p = Path(path)
    with fitz.open(str(p)) as doc:
        meta = doc.metadata or {}
        return {
            "path": str(p),
            "name": p.name,
            "size": p.stat().st_size,
            "page_count": doc.page_count,
            "metadata": {
                "title": meta.get("title") or "",
                "author": meta.get("author") or "",
                "subject": meta.get("subject") or "",
                "keywords": meta.get("keywords") or "",
                "creator": meta.get("creator") or "",
                "producer": meta.get("producer") or "",
                "creationDate": meta.get("creationDate") or "",
                "modDate": meta.get("modDate") or "",
            },
        }


def merge_pdfs(
    items: Sequence[Tuple[str | Path, str]],
    output_path: str | Path,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    """
    Merge multiple PDFs with per-file custom page ranges.
    items: list of (filepath, page_range_str)
    """
    if not items:
        raise ValueError("请至少添加一个 PDF 文件")

    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    merged = fitz.open()
    total_pages = 0

    try:
        for idx, (src_path, page_range) in enumerate(items):
            src_p = Path(src_path)
            if progress_cb:
                progress_cb(int((idx / len(items)) * 85), f"正在合并: {src_p.name}")
            with fitz.open(str(src_p)) as src:
                indices = parse_page_range(page_range, src.page_count)
                for pno in indices:
                    merged.insert_pdf(src, from_page=pno, to_page=pno)
                    total_pages += 1

        merged.set_metadata({"producer": "极速离线办公箱", "creator": "极速离线办公箱"})
        if progress_cb:
            progress_cb(95, "正在保存合并后的 PDF...")
        merged.save(str(out_path), garbage=4, deflate=True)
    finally:
        merged.close()

    if progress_cb:
        progress_cb(100, "PDF 合并完成")

    return {
        "output_path": str(out_path),
        "total_pages": total_pages,
        "source_count": len(items),
        "output_size": out_path.stat().st_size,
    }


def split_pdf(
    input_path: str | Path,
    output_dir: str | Path,
    mode: str = "everyN",
    range_text: str = "1-2; 3-4",
    every_n: int = 2,
    zip_path: Optional[str | Path] = None,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    """Split / extract PDF pages by range groups, every N pages, or individual pages."""
    in_p = Path(input_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    base = sanitize_filename(in_p.stem)

    with fitz.open(str(in_p)) as src:
        total_pages = src.page_count
        groups: List[Tuple[str, List[int], str]] = []

        if mode == "range":
            raw_groups = [g.strip() for g in re.split(r"[;；\n]+", range_text or "") if g.strip()]
            if not raw_groups:
                raise ValueError("请输入有效的页码范围（例如：1-2; 3-5）")
            for idx, grp in enumerate(raw_groups):
                indices = parse_page_range(grp, total_pages)
                suffix = f"提取_{re.sub(r'[^0-9\\-_]', '', grp) or idx + 1}" if len(raw_groups) == 1 else f"分段{idx + 1}"
                groups.append((f"{base}_{suffix}.pdf", indices, grp))
        elif mode == "everyN":
            step = max(1, int(every_n))
            for start in range(0, total_pages, step):
                end = min(total_pages, start + step)
                label = f"第{end}页" if start + 1 == end else f"第{start + 1}-{end}页"
                groups.append((f"{base}_{label}.pdf", list(range(start, end)), label))
        elif mode == "single":
            pad = max(2, len(str(total_pages)))
            for pno in range(total_pages):
                label = f"第{pno + 1:0{pad}d}页"
                groups.append((f"{base}_{label}.pdf", [pno], f"第 {pno + 1} 页"))
        else:
            raise ValueError(f"不支持的拆分模式: {mode}")

        created_files: List[Dict] = []
        for idx, (fname, indices, label) in enumerate(groups):
            if progress_cb:
                progress_cb(int(((idx + 1) / len(groups)) * 90), f"正在生成 {fname}")
            out_file = out_dir / fname
            sub = fitz.open()
            try:
                for pno in indices:
                    sub.insert_pdf(src, from_page=pno, to_page=pno)
                sub.set_metadata({"producer": "极速离线办公箱"})
                sub.save(str(out_file), garbage=4, deflate=True)
            finally:
                sub.close()
            created_files.append({
                "path": str(out_file),
                "name": fname,
                "pages_label": label,
                "page_count": len(indices),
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
        progress_cb(100, "PDF 拆分完成")

    return {
        "total_pages": total_pages,
        "files": created_files,
        "zip_path": final_zip,
    }


def _hex_to_rgb01(hex_color: str) -> Tuple[float, float, float]:
    h = (hex_color or "#475569").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if len(h) != 6:
        return (0.28, 0.33, 0.41)
    return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)


def watermark_pdf(
    input_path: str | Path,
    output_path: str | Path,
    text: str = "仅供内部查阅 · 严禁外传",
    opacity: float = 0.22,
    angle: float = 35.0,
    font_size: float = 28.0,
    color: str = "#475569",
    density: str = "normal",
    layout: str = "tiled",
) -> Dict:
    """
    Apply true vector diagonal Chinese text watermark using system CJK font via PyMuPDF Shape.
    Preserves crisp vector rendering AND searchable Chinese text at any zoom level!
    """
    clean_text = (text or "").strip()
    if not clean_text:
        raise ValueError("水印文字不能为空")

    font_path = find_chinese_font()
    if not font_path:
        raise RuntimeError("未在系统中找到可用的中文字体文件（如 msyh.ttc / simhei.ttf）")

    in_p = Path(input_path)
    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)

    rgb = _hex_to_rgb01(color)
    safe_opacity = max(0.04, min(0.95, float(opacity)))
    fsize = max(10.0, min(96.0, float(font_size)))
    gap_mult = 0.72 if density == "dense" else (1.45 if density == "sparse" else 1.0)

    # Measure text width accurately using PyMuPDF Font object
    zh_font = fitz.Font(fontfile=font_path)
    text_w = zh_font.text_length(clean_text, fontsize=fsize)
    text_h = fsize * 1.2

    with fitz.open(str(in_p)) as doc:
        page_count = doc.page_count
        for page in doc:
            page.insert_font(fontname="zhwm", fontfile=font_path)
            rect = page.rect
            w, h = rect.width, rect.height

            centers: List[Tuple[float, float]] = []
            if layout == "center":
                centers.append((w / 2.0, h / 2.0))
            else:
                step_x = max(text_w + 72.0, 175.0) * gap_mult
                step_y = max(text_h * 3.2, 145.0) * gap_mult
                y = -step_y * 0.2
                row_idx = 0
                while y <= h + step_y * 0.4:
                    offset_x = (row_idx % 2) * (step_x * 0.5)
                    x = -step_x * 0.2
                    while x <= w + step_x * 0.4:
                        centers.append((x + offset_x, y))
                        x += step_x
                    y += step_y
                    row_idx += 1

            rot_mat = fitz.Matrix(-float(angle))
            for cx, cy in centers:
                pivot = fitz.Point(cx, cy)
                origin = fitz.Point(cx - text_w / 2.0, cy + fsize * 0.35)
                page.insert_text(
                    origin,
                    clean_text,
                    fontsize=fsize,
                    fontname="zhwm",
                    color=rgb,
                    fill_opacity=safe_opacity,
                    morph=(pivot, rot_mat),
                    overlay=True,
                )

        try:
            doc.subset_fonts()
        except Exception:
            pass
        doc.save(str(out_p), garbage=4, deflate=True)

    return {
        "output_path": str(out_p),
        "page_count": page_count,
        "output_size": out_p.stat().st_size,
    }


def images_to_pdf(
    image_paths: Sequence[str | Path],
    output_path: str | Path,
    page_size: str = "a4-portrait",
    margin_mm: float = 12.0,
    fit_mode: str = "contain",
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    if not image_paths:
        raise ValueError("请至少选择一张图片")

    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    margin_pt = max(0.0, float(margin_mm)) * MM_TO_PT

    doc = fitz.open()
    try:
        for idx, img_path in enumerate(image_paths):
            p = Path(img_path)
            if progress_cb:
                progress_cb(int(((idx + 0.5) / len(image_paths)) * 90), f"正在合成: {p.name}")

            with Image.open(str(p)) as im:
                if im.mode in ("RGBA", "LA", "P"):
                    bg = Image.new("RGB", im.size, (255, 255, 255))
                    conv = im.convert("RGBA")
                    bg.paste(conv, mask=conv.split()[-1])
                    im_rgb = bg
                else:
                    im_rgb = im.convert("RGB")
                img_w, img_h = im_rgb.size
                buf = io.BytesIO()
                im_rgb.save(buf, format="JPEG", quality=92, optimize=True)
                img_bytes = buf.getvalue()

            if page_size == "a4-landscape":
                pw, ph = A4_H, A4_W
            elif page_size == "auto":
                pw = max(100.0, img_w * 0.75 + margin_pt * 2)
                ph = max(100.0, img_h * 0.75 + margin_pt * 2)
            else:
                pw, ph = A4_W, A4_H

            page = doc.new_page(width=pw, height=ph)
            avail_w = max(20.0, pw - margin_pt * 2)
            avail_h = max(20.0, ph - margin_pt * 2)

            if fit_mode == "cover":
                scale = max(avail_w / img_w, avail_h / img_h)
            else:
                scale = min(avail_w / img_w, avail_h / img_h)

            dw = img_w * scale
            dh = img_h * scale
            x0 = (pw - dw) / 2.0
            y0 = (ph - dh) / 2.0
            rect = fitz.Rect(x0, y0, x0 + dw, y0 + dh)
            page.insert_image(rect, stream=img_bytes)

        doc.set_metadata({"producer": "极速离线办公箱"})
        try:
            doc.subset_fonts()
        except Exception:
            pass
        doc.save(str(out_p), garbage=4, deflate=True)
    finally:
        doc.close()

    if progress_cb:
        progress_cb(100, "图片转 PDF 完成")

    return {
        "output_path": str(out_p),
        "page_count": len(image_paths),
        "output_size": out_p.stat().st_size,
    }


def pdf_to_pngs(
    input_path: str | Path,
    output_dir: str | Path,
    dpi: int = 180,
    page_range: str = "",
    zip_path: Optional[str | Path] = None,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    in_p = Path(input_path)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    base = sanitize_filename(in_p.stem)
    zoom = max(0.5, float(dpi) / 72.0)
    mat = fitz.Matrix(zoom, zoom)

    images: List[Dict] = []
    with fitz.open(str(in_p)) as doc:
        total = doc.page_count
        indices = parse_page_range(page_range, total)
        pad = max(2, len(str(total)))
        for idx, pno in enumerate(indices):
            if progress_cb:
                progress_cb(int(((idx + 0.5) / len(indices)) * 90), f"正在导出第 {pno + 1}/{total} 页")
            page = doc[pno]
            pix = page.get_pixmap(matrix=mat, alpha=False)
            fname = f"{base}_第{pno + 1:0{pad}d}页.png"
            out_file = out_dir / fname
            pix.save(str(out_file))
            images.append({
                "path": str(out_file),
                "name": fname,
                "page_number": pno + 1,
                "width": pix.width,
                "height": pix.height,
                "size": out_file.stat().st_size,
            })

    final_zip = None
    if zip_path:
        zp = Path(zip_path)
        zp.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(str(zp), "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for im in images:
                zf.write(im["path"], arcname=im["name"])
        final_zip = str(zp)

    if progress_cb:
        progress_cb(100, "PDF 转 PNG 完成")

    return {"images": images, "total_pages": total, "zip_path": final_zip}


def optimize_and_clean_pdf(
    input_path: str | Path,
    output_path: str | Path,
    mode: str = "compress",
    clean_metadata: bool = True,
    jpeg_quality: int = 60,
    dpi: int = 120,
    progress_cb: Optional[Callable[[int, str], None]] = None,
) -> Dict:
    in_p = Path(input_path)
    out_p = Path(output_path)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    orig_size = in_p.stat().st_size

    if mode == "compress":
        zoom = max(0.7, float(dpi) / 72.0)
        mat = fitz.Matrix(zoom, zoom)
        with fitz.open(str(in_p)) as src:
            out = fitz.open()
            try:
                total = src.page_count
                for pno in range(total):
                    if progress_cb:
                        progress_cb(int(((pno + 1) / total) * 88), f"正在压缩第 {pno + 1}/{total} 页")
                    page = src[pno]
                    rect = page.rect
                    pix = page.get_pixmap(matrix=mat, alpha=False)
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    buf = io.BytesIO()
                    im.save(buf, format="JPEG", quality=max(20, min(95, int(jpeg_quality))), optimize=True)
                    new_page = out.new_page(width=rect.width, height=rect.height)
                    new_page.insert_image(rect, stream=buf.getvalue())

                if clean_metadata:
                    out.set_metadata({})
                    try:
                        out.del_xml_metadata()
                    except Exception:
                        pass
                else:
                    out.set_metadata(src.metadata or {})
                out.save(str(out_p), garbage=4, deflate=True, clean=True)
            finally:
                out.close()
    else:
        if progress_cb:
            progress_cb(40, "正在执行无损结构优化与隐私清理...")
        with fitz.open(str(in_p)) as doc:
            if clean_metadata:
                doc.set_metadata({})
                try:
                    doc.del_xml_metadata()
                except Exception:
                    pass
                doc.scrub(
                    metadata=True,
                    xml_metadata=True,
                    thumbnails=True,
                    reset_fields=False,
                    reset_responses=False,
                )
            doc.save(str(out_p), garbage=4, deflate=True, clean=True)

    new_size = out_p.stat().st_size
    saved_pct = round(((orig_size - new_size) / orig_size) * 100.0, 1) if orig_size > 0 else 0.0
    if progress_cb:
        progress_cb(100, "优化与清理完成")

    return {
        "output_path": str(out_p),
        "original_size": orig_size,
        "new_size": new_size,
        "saved_percent": saved_pct,
        "cleaned_metadata": clean_metadata,
    }
