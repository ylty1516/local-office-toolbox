# Local Office Toolbox (极速离线办公箱)

![Local Office Toolbox Banner](docs/screenshots/cover-office-hero.png)

> **100% Local & Offline · Zero Server Uploads · Privacy-First PDF + Excel Batch Processing Toolkit**

[中文文档 (README.md)](README.md) · [Get Pro Offline Edition (Windows Standalone .exe)](https://jungal.live/buy?sku=OFF)


🌐 **Live Zero-Upload Browser Demo (No Login Required)**: **[https://jungal.live/office/?lang=en](https://jungal.live/office/?lang=en)**

![LocalBox Studio English UI](assets/ui-en-mode.png)

---

## Overview

**Local Office Toolbox** replaces expensive PDF/office subscriptions and risky online converters with a fast, 100% local, zero-upload PDF + Excel batch toolkit that works completely offline in both browser and native Windows desktop modes.

### PDF Local Toolkit
1. **Merge PDFs**: Drag-and-drop reordering with custom per-file page ranges (e.g., `1-3, 5`).
2. **Split / Extract PDF**: Split by custom range groups (`1-2; 3-5`), every N pages, or extract individual pages into a ZIP archive.
3. **Batch Diagonal Watermark (Full CJK Support)**: Custom Chinese/Unicode text, opacity, angle, font size, color, density, and live A4 preview — zero missing glyphs.
4. **Images ↔ PDF**: Combine JPG/PNG/WebP into A4 Portrait/Landscape/Auto PDF with margins, or export PDF pages to high-DPI PNG images (144–300 DPI).
5. **Compress & Metadata Privacy Cleaner**: Inspect and wipe Author, Creator, Producer, Subject, and Date metadata; supports both lossless object-stream optimization and strong image recompression.

### Excel Local Toolkit
1. **Multi-Workbook / Multi-Sheet Smart Merger**: Merge multiple `.xlsx`, `.xls`, and `.csv` (UTF-8 & GBK auto-detected) files & sheets into one styled `.xlsx` with automatic `来源文件名` column and header normalization.
2. **Split One Excel by Column**: Group any master workbook by Department / Region / Owner into separate formatted `.xlsx` workbooks (with optional summary rows) packaged as ZIP.
3. **Two-Table Smart Reconciliation / Diff**: Compare Table A vs Table B by Key Column (Order ID / Employee ID / Name), detect intra-table duplicate keys, and export a 4-sheet color-coded reconciliation `.xlsx` (Match / Value Diff / Only in A / Only in B).

---

## Verified Local Benchmarks

Tested locally on Windows 11 (Python 3.12 + Node.js 24, 0 bytes network upload):
- **105 Chinese Excel Workbooks Merge**: `0.41s` (styled output, source column & normalized headers verified)
- **PDF Image Compression + Full Metadata Wipe**: `139 KB -> 47 KB (-65.9%)` with 100% metadata erasure
- **Two-Table Reconciliation Diff**: `< 0.15s` with 4-color styled diff output & duplicate key detection

---

## Open-Source Core vs Pro Offline Edition

The core engine and web app are **MIT open-source**. For non-technical office users and teams who want zero setup, unlimited batch processing, full multi-file ZIP exports, a pre-packaged **Windows standalone `.exe`** (built for 100+ workbooks & large PDFs), and a single-file offline Web Pro build:

👉 **[Get Local Office Toolbox Pro Offline Edition](https://jungal.live/buy?sku=OFF)**

---

## Quick Start & Tests

```bash
npm install
npm run dev

# Run Python desktop engine automated E2E tests (PDF + Excel + 105-workbook benchmark)
pip install "pymupdf==1.25.5" openpyxl xlrd pillow
python tests/test_desktop_engines.py
```

## License

MIT License — see [LICENSE](LICENSE).

---

## ⛵ QingZhou Studio Offline Productivity Suite / 轻舟效率工坊开源矩阵

Explore all 4 privacy-first, zero-upload tools at **[https://jungal.live](https://jungal.live)** — or grab the **[All-Access Offline Lifetime Bundle ($29 — includes CineShot Pro + all 3 utilities)](https://jungal.live/buy?sku=ALL)** (includes all 3 Windows offline `.exe` editions + 1 universal Ed25519 Pro key).

| Tool | What It Solves Locally | Free Online Demo | Open-Source Repo |
| :--- | :--- | :---: | :---: |
| 🎬 **CineShot Studio / 录屏工坊** *(Flagship)* | 100% Local Windows & Browser Screen Studio Alternative — Spring Auto-Zoom, OBS MP4 Motion Scan & 48kHz AAC WebCodecs MP4/GIF | [Live Studio](https://jungal.live/studio/) | [GitHub](https://github.com/ylty1516/cineshot-studio) |
| 🎉 **StarAura 3D Raffle / 星耀年会 3D** | Offline 60fps 3D Big-Screen Party & Event Lucky Draw (Excel Import/Export, Zero Wi-Fi) | [Live Demo](https://jungal.live/lottery/) | [GitHub](https://github.com/ylty1516/xingyao-lottery-3d) |
| 🧾 **PiaoHuiTong / 票汇通** | 100% Local Chinese e-Invoice (PDF / OFD / XML) Batch Parser to Excel + Duplicate Check + A4 Print | [Live Demo](https://jungal.live/invoice/) | [GitHub](https://github.com/ylty1516/piaohuitong-invoice-excel) |
| 🧰 **LocalBox Studio / 极速离线办公箱** *(this repo)* | 100% Local Zero-Upload PDF (Merge/Split/Watermark/Compress) & Excel (Merge/Split/2-Table Diff) | [Live Demo](https://jungal.live/office/) | [GitHub](https://github.com/ylty1516/local-office-toolbox) |
