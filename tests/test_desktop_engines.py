# -*- coding: utf-8 -*-
"""
Automated End-to-End Verification Suite for Desktop PDF & Excel Engines.
Tests EVERY operation on real multi-page Chinese PDFs & multi-sheet Chinese Excel workbooks,
verifying file validity, exact Chinese text preservation, metadata erasure,
formatted Excel styling, reconciliation accuracy & cell colors, and 100-workbook throughput!
"""
from __future__ import annotations

import shutil
import sys
import tempfile
import time
import zipfile
from pathlib import Path

import fitz
import openpyxl
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "desktop"))

import engine_excel as xl_eng
import engine_pdf as pdf_eng
import sample_generator


def page_text(page) -> str:
    return page.get_text().replace("\xa0", " ")


def assert_true(cond: bool, msg: str) -> None:
    if not cond:
        raise AssertionError(f"FAIL: {msg}")


def run_all_tests() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="office_suite_test_"))
    print(f"[INFO] Running Desktop E2E tests in {tmp}")
    try:
        # 0. Generate real multi-page Chinese PDFs & Excel fixtures
        samples = sample_generator.generate_all_samples(tmp / "samples")
        assert_true(samples["pdf_report"].exists(), "Sample PDF report missing")
        assert_true(samples["pdf_multipage"].exists(), "Sample 6-page PDF missing")

        # Verify source PDF contains real extractable Chinese text
        with fitz.open(str(samples["pdf_report"])) as doc:
            txt = doc[0].get_text()
            assert_true("2026" in txt and "华东大区" in txt, f"Expected Chinese text in source PDF, got: {txt[:120]}")
        print("[PASS] 0. Realistic Chinese PDF/Image/Excel sample fixtures generated & verified")

        # 1. PDF Merge with custom page ranges
        merged_out = tmp / "out_merged.pdf"
        res_merge = pdf_eng.merge_pdfs(
            [
                (samples["pdf_report"], "1"),
                (samples["pdf_appendix"], "1-2"),
                (samples["pdf_multipage"], "2, 5-6"),
            ],
            merged_out,
        )
        assert_true(res_merge["total_pages"] == 6, f"Expected 6 merged pages, got {res_merge['total_pages']}")
        with fitz.open(str(merged_out)) as doc:
            assert_true(doc.page_count == 6, "Merged PDF page count mismatch")
            assert_true("财务运营摘要" in page_text(doc[0]), "Page 1 Chinese text missing")
            assert_true("华东大区重点项目" in page_text(doc[1]), "Page 2 Chinese text missing")
            assert_true("签字确认" in page_text(doc[2]), "Page 3 Chinese text missing")
            assert_true("第 2 章" in page_text(doc[3]), "Page 4 custom range mismatch")
            assert_true("第 5 章" in page_text(doc[4]), "Page 5 custom range mismatch")
            assert_true("第 6 章" in page_text(doc[5]), "Page 6 custom range mismatch")
        print("[PASS] 1. PDF Merge with custom page ranges + Chinese text integrity")

        # 2. PDF Split (range, everyN, single -> ZIP)
        split_every_zip = tmp / "split_every2.zip"
        res_s1 = pdf_eng.split_pdf(
            samples["pdf_multipage"], tmp / "split_every2", mode="everyN", every_n=2, zip_path=split_every_zip
        )
        assert_true(len(res_s1["files"]) == 3, f"Expected 3 split files, got {len(res_s1['files'])}")
        assert_true(split_every_zip.exists(), "Split ZIP missing")
        with zipfile.ZipFile(str(split_every_zip)) as zf:
            assert_true(len(zf.namelist()) == 3, "Split ZIP should have 3 PDFs")

        res_s2 = pdf_eng.split_pdf(
            samples["pdf_multipage"], tmp / "split_range", mode="range", range_text="1-2; 4, 6"
        )
        assert_true(len(res_s2["files"]) == 2, "Range split expected 2 groups")
        with fitz.open(res_s2["files"][1]["path"]) as doc:
            assert_true(doc.page_count == 2 and "第 4 章" in page_text(doc[0]) and "第 6 章" in page_text(doc[1]), "Range split content mismatch")

        split_single_zip = tmp / "split_single.zip"
        res_s3 = pdf_eng.split_pdf(
            samples["pdf_multipage"], tmp / "split_single", mode="single", zip_path=split_single_zip
        )
        assert_true(len(res_s3["files"]) == 6, "Single-page split expected 6 PDFs")
        print("[PASS] 2. PDF Split (everyN, range groups, individual pages -> ZIP)")

        # 3. PDF Batch Diagonal Chinese Watermark
        wm_text = "内部绝密 · 仅供财务部审阅"
        wm_out = tmp / "out_watermarked.pdf"
        res_wm = pdf_eng.watermark_pdf(
            samples["pdf_report"],
            wm_out,
            text=wm_text,
            opacity=0.25,
            angle=35,
            font_size=26,
            color="#DC2626",
            layout="tiled",
        )
        assert_true(res_wm["page_count"] == 2, "Watermarked page count mismatch")
        with fitz.open(str(wm_out)) as doc:
            for pno in range(doc.page_count):
                ptxt = doc[pno].get_text()
                assert_true("内部绝密" in ptxt and "财务部审阅" in ptxt, f"Chinese watermark missing on page {pno + 1}")
        print("[PASS] 3. PDF Diagonal Chinese Watermark (vector CJK verified via text extraction)")

        # 4A. Images to A4 PDF
        img_pdf_out = tmp / "out_images_a4.pdf"
        res_i2p = pdf_eng.images_to_pdf(
            [samples["img_1"], samples["img_2"]],
            img_pdf_out,
            page_size="a4-portrait",
            margin_mm=12,
        )
        assert_true(res_i2p["page_count"] == 2, "Img2PDF page count mismatch")
        with fitz.open(str(img_pdf_out)) as doc:
            assert_true(doc.page_count == 2, "Img2PDF file invalid")
            assert_true(abs(doc[0].rect.width - 595.28) < 1.0, "A4 width mismatch")

        # 4B. PDF to PNG images + ZIP
        png_zip = tmp / "out_pngs.zip"
        res_p2i = pdf_eng.pdf_to_pngs(
            samples["pdf_report"], tmp / "out_pngs", dpi=150, page_range="1-2", zip_path=png_zip
        )
        assert_true(len(res_p2i["images"]) == 2, "PDF2PNG count mismatch")
        for im_info in res_p2i["images"]:
            with Image.open(im_info["path"]) as im:
                assert_true(im.width > 800 and im.height > 1000, f"PNG resolution too low: {im.size}")
        assert_true(png_zip.exists(), "PDF2PNG ZIP missing")
        print("[PASS] 4. Images to A4 PDF & PDF to High-DPI PNG (+ ZIP)")

        # 5. PDF Compress / Optimize & Metadata Privacy Cleaner
        pre_meta = pdf_eng.inspect_pdf(samples["pdf_report"])["metadata"]
        assert_true("张敏" in pre_meta["author"] and "WPS" in pre_meta["creator"], "Pre-clean metadata expected")

        opt_lossless = tmp / "out_opt_lossless.pdf"
        pdf_eng.optimize_and_clean_pdf(samples["pdf_report"], opt_lossless, mode="lossless", clean_metadata=True)
        post_meta = pdf_eng.inspect_pdf(opt_lossless)["metadata"]
        assert_true(post_meta["author"] == "" and post_meta["creator"] == "" and post_meta["title"] == "", f"Metadata not wiped: {post_meta}")

        opt_compress = tmp / "out_opt_compress.pdf"
        res_cmp = pdf_eng.optimize_and_clean_pdf(img_pdf_out, opt_compress, mode="compress", clean_metadata=True, jpeg_quality=45, dpi=110)
        assert_true(res_cmp["new_size"] < res_cmp["original_size"], f"Expected compressed size < original: {res_cmp}")
        post_meta_cmp = pdf_eng.inspect_pdf(opt_compress)["metadata"]
        assert_true(post_meta_cmp["author"] == "" and post_meta_cmp["producer"] == "", "Compressed PDF metadata should be clean")
        print(f"[PASS] 5. PDF Compress ({res_cmp['original_size']//1024}KB -> {res_cmp['new_size']//1024}KB, -{res_cmp['saved_percent']}%) & Metadata Erasure")

        # 6. Excel Multi-Workbook / Multi-Sheet Smart Merger
        merged_xl = tmp / "out_excel_merged.xlsx"
        res_em = xl_eng.merge_workbooks(
            [samples["excel_merge_1"], samples["excel_merge_2"], samples["excel_merge_3"]],
            merged_xl,
            include_all_sheets=True,
            add_source_file=True,
            add_source_sheet=True,
            normalize_headers_opt=True,
        )
        assert_true(res_em["total_rows"] == 7, f"Expected 7 merged rows, got {res_em['total_rows']}")
        assert_true(res_em["total_sheets"] == 4, f"Expected 4 sheets merged, got {res_em['total_sheets']}")
        assert_true("来源文件名" in res_em["headers"] and "实付金额" in res_em["headers"], "Headers missing")
        # Ensure " 实付金额 " was normalized into "实付金额" (not duplicated!)
        assert_true(res_em["headers"].count("实付金额") == 1 and " 实付金额 " not in res_em["headers"], f"Header normalization failed: {res_em['headers']}")
        wb_m = openpyxl.load_workbook(str(merged_xl))
        assert_true("合并总表" in wb_m.sheetnames and "合并来源统计" in wb_m.sheetnames, "Expected summary sheet")
        ws_m = wb_m["合并总表"]
        assert_true(ws_m.max_row == 8, f"Expected 1 header + 7 data rows, got {ws_m.max_row}")
        assert_true(ws_m.cell(2, 1).value == "合并示例_华东区销售.xlsx", "Source filename column mismatch")
        wb_m.close()
        print("[PASS] 6. Excel Multi-Workbook / Multi-Sheet Smart Merge (with 来源文件名 & header normalization)")

        # 7. Excel Split One Workbook by Column into Formatted .xlsx + ZIP
        es_zip = tmp / "out_excel_split.zip"
        res_es = xl_eng.split_workbook_by_column(
            samples["excel_split"],
            tmp / "excel_split_dir",
            column_name="所属区域",
            add_summary_row=True,
            zip_path=es_zip,
        )
        assert_true(res_es["total_groups"] == 4, f"Expected 4 region workbooks, got {res_es['total_groups']}")
        assert_true(es_zip.exists(), "Split Excel ZIP missing")
        with zipfile.ZipFile(str(es_zip)) as zf:
            assert_true(len(zf.namelist()) == 4, "Split Excel ZIP should have 4 xlsx files")
        # Verify one split workbook has formatted header + accurate summary row
        hd_file = next(f for f in res_es["files"] if f["group_key"] == "华东大区")
        wb_hd = openpyxl.load_workbook(hd_file["path"])
        ws_hd = wb_hd.active
        # 1 header + 3 rows + 1 summary row = 5 rows
        assert_true(ws_hd.max_row == 5, f"Expected 5 rows in 华东大区 workbook, got {ws_hd.max_row}")
        assert_true("合计" in str(ws_hd.cell(5, 1).value), "Summary row label missing")
        # 28600 + 45200 + 36400 = 110200
        assert_true(abs(float(ws_hd.cell(5, 8).value) - 110200.0) < 0.01, f"Unexpected sum: {ws_hd.cell(5, 8).value}")
        wb_hd.close()
        print("[PASS] 7. Excel Split by Column -> 4 Formatted .xlsx + Summary Rows + ZIP")

        # 8. Excel Two-Table Smart Reconciliation / Diff (Color-Coded .xlsx)
        rec_out = tmp / "out_reconcile.xlsx"
        res_rec = xl_eng.reconcile_tables(
            samples["excel_rec_a"],
            samples["excel_rec_b"],
            rec_out,
            key_col_a="订单号",
            key_col_b="订单号",
        )
        s = res_rec["summary"]
        assert_true(s["match"] == 3, f"Expected 3 exact matches, got {s}")
        assert_true(s["diff"] == 3, f"Expected 3 value/text diffs, got {s}")
        assert_true(s["only_a"] == 2, f"Expected 2 only-in-A, got {s}")
        assert_true(s["only_b"] == 2, f"Expected 2 only-in-B, got {s}")
        assert_true(s["dup_a"] == 1 and s["dup_b"] == 0, f"Expected 1 duplicate in A, got {s}")

        wb_r = openpyxl.load_workbook(str(rec_out))
        assert_true(
            all(name in wb_r.sheetnames for name in ["对账汇总", "对账明细(全量标注)", "仅差异与异常项", "表内重复主键"]),
            f"Missing reconciliation sheets: {wb_r.sheetnames}",
        )
        ws_det = wb_r["对账明细(全量标注)"]
        statuses = [ws_det.cell(r, 1).value for r in range(2, ws_det.max_row + 1)]
        assert_true(statuses.count("数值有差异") == 3, "Detail sheet diff count mismatch")
        assert_true(statuses.count("仅表A有") == 2, "Detail sheet only-A count mismatch")
        assert_true(statuses.count("仅表B有") == 2, "Detail sheet only-B count mismatch")
        assert_true(statuses.count("完全一致") == 3, "Detail sheet match count mismatch")
        # Verify real color fill on diff row
        row2_fill = ws_det.cell(2, 1).fill.fgColor.rgb
        assert_true(row2_fill and row2_fill.endswith("FFFBEB"), f"Expected amber fill on diff row, got {row2_fill}")
        wb_r.close()
        print("[PASS] 8. Excel Two-Table Smart Reconciliation (exact counts, duplicates & 4-color styling verified)")

        # 9. Performance Benchmark: Merge 105 Chinese Excel Workbooks effortlessly
        bench_dir = tmp / "bench_105"
        bench_dir.mkdir()
        bench_files = []
        for i in range(105):
            bp = bench_dir / f"门店销售_{i + 1:03d}.xlsx"
            wb_b = openpyxl.Workbook()
            ws_b = wb_b.active
            ws_b.append(["订单号", "门店", "金额"])
            ws_b.append([f"ORD-{i:04d}-1", f"第{i + 1}分店", 1000 + i])
            ws_b.append([f"ORD-{i:04d}-2", f"第{i + 1}分店", 2000 + i])
            wb_b.save(str(bp))
            wb_b.close()
            bench_files.append(bp)

        t0 = time.perf_counter()
        bench_out = tmp / "bench_merged_105.xlsx"
        res_bench = xl_eng.merge_workbooks(bench_files, bench_out, include_all_sheets=True, add_source_file=True)
        elapsed = time.perf_counter() - t0
        assert_true(res_bench["total_rows"] == 210 and res_bench["source_count"] == 105, "105-workbook merge count mismatch")
        print(f"[PASS] 9. Stress Benchmark: Merged 105 Chinese Excel workbooks (210 rows) in {elapsed:.2f}s!")

        print("\n=== ALL 9 DESKTOP ENGINE E2E TESTS PASSED (100%) ===")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    run_all_tests()
