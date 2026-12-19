import { PDFDocument, PDFName, degrees } from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist/build/pdf.mjs';
import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs';
import JSZip from 'jszip';

// Bind bundled PDF.js worker in memory so it runs 100% offline with zero network/CORS issues
// (works identically over HTTP/HTTPS and file:// single-file offline builds).
if (typeof globalThis !== 'undefined' && !globalThis.pdfjsWorker) {
  globalThis.pdfjsWorker = pdfjsWorker;
}

const A4_WIDTH = 595.28;
const A4_HEIGHT = 841.89;
const MM_TO_PT = 72 / 25.4;

export function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes < 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function sanitizeFilename(name) {
  return String(name || 'output')
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 120) || 'output';
}

export function stripExtension(filename) {
  return String(filename || 'document').replace(/\.[^.]+$/, '');
}

/**
 * Parse a human page range like "1-3, 5, 7-9" into 0-based page indices.
 */
export function parsePageRange(rangeStr, totalPages) {
  const cleaned = String(rangeStr || '').trim();
  if (!cleaned || /^(all|全部|\*)$/i.test(cleaned)) {
    return Array.from({ length: totalPages }, (_, i) => i);
  }
  const normalized = cleaned
    .replace(/[，、]/g, ',')
    .replace(/[—–~至到]/g, '-');
  const tokens = normalized.split(',').map((s) => s.trim()).filter(Boolean);
  const indices = [];
  for (const token of tokens) {
    if (token.includes('-')) {
      const parts = token.split('-').map((p) => p.trim());
      if (parts.length !== 2) {
        throw new Error(`页码范围格式无效: "${token}"（示例：1-3, 5）`);
      }
      const start = parts[0] === '' ? 1 : Number.parseInt(parts[0], 10);
      const end = parts[1] === '' ? totalPages : Number.parseInt(parts[1], 10);
      if (!Number.isInteger(start) || !Number.isInteger(end) || start < 1 || end < 1) {
        throw new Error(`页码必须为正整数: "${token}"`);
      }
      if (start > totalPages || end > totalPages) {
        throw new Error(`页码超出文档总页数 (${totalPages} 页): "${token}"`);
      }
      const step = start <= end ? 1 : -1;
      for (let p = start; step > 0 ? p <= end : p >= end; p += step) {
        indices.push(p - 1);
      }
    } else {
      const p = Number.parseInt(token, 10);
      if (!Number.isInteger(p) || p < 1 || p > totalPages) {
        throw new Error(`页码 "${token}" 超出范围 (1-${totalPages})`);
      }
      indices.push(p - 1);
    }
  }
  if (!indices.length) {
    throw new Error('未解析到有效页码');
  }
  return indices;
}

/**
 * Inspect PDF page count & metadata without modifying it.
 */
export async function inspectPdf(bytes) {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false });
  const safeDate = (fn) => {
    try {
      const d = fn();
      return d ? d.toISOString().replace('T', ' ').slice(0, 19) : '';
    } catch {
      return '';
    }
  };
  return {
    pageCount: doc.getPageCount(),
    size: bytes.byteLength,
    metadata: {
      title: doc.getTitle() || '',
      author: doc.getAuthor() || '',
      subject: doc.getSubject() || '',
      keywords: doc.getKeywords() || '',
      creator: doc.getCreator() || '',
      producer: doc.getProducer() || '',
      creationDate: safeDate(() => doc.getCreationDate()),
      modificationDate: safeDate(() => doc.getModificationDate()),
    },
  };
}

/**
 * 1. Merge multiple PDFs with custom per-file page ranges.
 */
export async function mergePdfs(items, onProgress) {
  if (!items || !items.length) {
    throw new Error('请至少添加一个 PDF 文件');
  }
  const merged = await PDFDocument.create();
  let totalPages = 0;

  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    onProgress?.(Math.round((i / items.length) * 85), `正在合并: ${item.name}`);
    const src = await PDFDocument.load(item.bytes, { ignoreEncryption: true });
    const count = src.getPageCount();
    const indices = parsePageRange(item.pageRange, count);
    const copiedPages = await merged.copyPages(src, indices);
    for (const page of copiedPages) {
      merged.addPage(page);
      totalPages += 1;
    }
  }

  merged.setProducer('极速离线办公箱 (Local Office Toolbox)');
  merged.setCreator('极速离线办公箱');
  onProgress?.(95, '正在生成合并后的 PDF...');
  const outBytes = await merged.save({ useObjectStreams: true });
  onProgress?.(100, '合并完成');
  return {
    bytes: outBytes,
    totalPages,
    sourceCount: items.length,
  };
}

/**
 * 2. Split / Extract PDF pages by range groups, every N pages, or individual pages.
 */
export async function splitPdf(bytes, filename, options = {}, onProgress) {
  const { mode = 'range', rangeText = '1-2', everyN = 2 } = options;
  const src = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const totalPages = src.getPageCount();
  const base = sanitizeFilename(stripExtension(filename));

  const groups = [];
  if (mode === 'range') {
    const rawGroups = String(rangeText || '')
      .split(/[;；\n]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (!rawGroups.length) {
      throw new Error('请输入要提取的页码范围，例如：1-3, 5');
    }
    for (let idx = 0; idx < rawGroups.length; idx++) {
      const indices = parsePageRange(rawGroups[idx], totalPages);
      const suffix = rawGroups.length === 1
        ? `提取_${rawGroups[idx].replace(/[^\d\-_,]/g, '') || 'custom'}`
        : `分段${idx + 1}`;
      groups.push({
        name: `${base}_${suffix}.pdf`,
        indices,
        pagesLabel: rawGroups[idx],
      });
    }
  } else if (mode === 'everyN') {
    const step = Math.max(1, Number.parseInt(everyN, 10) || 1);
    for (let start = 0; start < totalPages; start += step) {
      const end = Math.min(totalPages, start + step);
      const indices = [];
      for (let p = start; p < end; p++) indices.push(p);
      const label = start + 1 === end ? `第${end}页` : `第${start + 1}-${end}页`;
      groups.push({
        name: `${base}_${label}.pdf`,
        indices,
        pagesLabel: label,
      });
    }
  } else if (mode === 'single') {
    const pad = String(totalPages).length;
    for (let p = 0; p < totalPages; p++) {
      const num = String(p + 1).padStart(Math.max(2, pad), '0');
      groups.push({
        name: `${base}_第${num}页.pdf`,
        indices: [p],
        pagesLabel: `第 ${p + 1} 页`,
      });
    }
  } else {
    throw new Error(`不支持的拆分模式: ${mode}`);
  }

  const outputFiles = [];
  for (let i = 0; i < groups.length; i++) {
    const g = groups[i];
    onProgress?.(Math.round(((i + 1) / groups.length) * 95), `正在生成 ${g.name}`);
    const outDoc = await PDFDocument.create();
    const pages = await outDoc.copyPages(src, g.indices);
    for (const p of pages) outDoc.addPage(p);
    outDoc.setProducer('极速离线办公箱');
    const outBytes = await outDoc.save({ useObjectStreams: true });
    outputFiles.push({
      name: g.name,
      bytes: outBytes,
      pagesLabel: g.pagesLabel,
      pageCount: g.indices.length,
    });
  }

  onProgress?.(100, '拆分完成');
  return { files: outputFiles, totalPages };
}

/**
 * Render crisp Chinese text stamp to PNG bytes via Canvas (supports 100% CJK characters offline).
 */
async function createWatermarkStampPng(text, fontSize, color) {
  const scale = 3;
  const fontStack = '"Microsoft YaHei", "PingFang SC", "Noto Sans SC", "SimHei", sans-serif';
  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d');
  const scaledFont = Math.max(12, fontSize) * scale;
  ctx.font = `700 ${scaledFont}px ${fontStack}`;
  const metrics = ctx.measureText(text);
  const padX = Math.round(scaledFont * 0.45);
  const padY = Math.round(scaledFont * 0.45);
  const w = Math.max(64, Math.ceil(metrics.width + padX * 2));
  const h = Math.max(48, Math.ceil(scaledFont * 1.35 + padY * 2));

  canvas.width = w;
  canvas.height = h;
  ctx.clearRect(0, 0, w, h);
  ctx.font = `700 ${scaledFont}px ${fontStack}`;
  ctx.fillStyle = color || '#64748B';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText(text, w / 2, h / 2);

  const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
  const ab = await blob.arrayBuffer();
  return {
    pngBytes: new Uint8Array(ab),
    widthPt: w / scale,
    heightPt: h / scale,
  };
}

/**
 * Live A4 preview for the Watermark settings panel.
 */
export function renderWatermarkPreview(canvas, options = {}) {
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  const cssW = canvas.clientWidth || 260;
  const cssH = Math.round(cssW * (297 / 210));
  canvas.width = cssW * dpr;
  canvas.height = cssH * dpr;
  ctx.scale(dpr, dpr);

  // White paper background + subtle mock document lines
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, cssW, cssH);

  ctx.fillStyle = '#E2E8F0';
  ctx.fillRect(22, 24, cssW * 0.46, 10);
  ctx.fillStyle = '#F1F5F9';
  for (let y = 48; y < cssH - 36; y += 15) {
    const lineW = (y % 45 === 3) ? cssW * 0.55 : cssW - 44;
    ctx.fillRect(22, y, lineW, 6);
  }

  const text = (options.text || '仅供内部查阅 · 严禁外传').trim();
  if (!text) return;
  const scaleFactor = cssW / A4_WIDTH;
  const fontSize = Math.max(8, (Number(options.fontSize) || 28) * scaleFactor);
  const angleRad = (-(Number(options.angle) || 35) * Math.PI) / 180;
  const opacity = Math.min(0.9, Math.max(0.04, Number(options.opacity) || 0.22));
  const color = options.color || '#64748B';
  const layout = options.layout || 'tiled';
  const density = options.density || 'normal';

  ctx.save();
  ctx.globalAlpha = opacity;
  ctx.fillStyle = color;
  ctx.font = `700 ${fontSize}px "Microsoft YaHei", "PingFang SC", "Noto Sans SC", "SimHei", sans-serif`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';

  if (layout === 'center') {
    ctx.translate(cssW / 2, cssH / 2);
    ctx.rotate(angleRad);
    ctx.fillText(text, 0, 0);
  } else {
    const gapMult = density === 'dense' ? 0.72 : density === 'sparse' ? 1.45 : 1.0;
    const textW = Math.max(ctx.measureText(text).width, 40);
    const stepX = (textW + 38 * scaleFactor * 2) * gapMult;
    const stepY = Math.max(fontSize * 3.8, 52) * gapMult;
    for (let y = -cssH * 0.2; y <= cssH * 1.2; y += stepY) {
      const rowOffset = (Math.round(y / stepY) % 2) * (stepX * 0.5);
      for (let x = -cssW * 0.3; x <= cssW * 1.3; x += stepX) {
        ctx.save();
        ctx.translate(x + rowOffset, y);
        ctx.rotate(angleRad);
        ctx.fillText(text, 0, 0);
        ctx.restore();
      }
    }
  }
  ctx.restore();
}

/**
 * 3. Apply Diagonal Chinese Text Watermark to a PDF.
 */
export async function watermarkPdf(bytes, options = {}) {
  const {
    text = '仅供内部查阅 · 严禁外传',
    opacity = 0.22,
    angle = 35,
    fontSize = 28,
    color = '#64748B',
    density = 'normal',
    layout = 'tiled',
  } = options;

  const cleanText = String(text || '').trim();
  if (!cleanText) {
    throw new Error('请输入水印文字内容');
  }

  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const stamp = await createWatermarkStampPng(cleanText, Number(fontSize) || 28, color);
  const embeddedImg = await doc.embedPng(stamp.pngBytes);

  const pages = doc.getPages();
  const rad = ((Number(angle) || 0) * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const imgW = stamp.widthPt;
  const imgH = stamp.heightPt;
  const safeOpacity = Math.min(0.95, Math.max(0.04, Number(opacity) || 0.22));
  const gapMult = density === 'dense' ? 0.72 : density === 'sparse' ? 1.45 : 1.0;

  const drawCenteredAt = (page, cx, cy) => {
    // Rotate around stamp center (cx, cy)
    const x = cx - (imgW / 2) * cos + (imgH / 2) * sin;
    const y = cy - (imgW / 2) * sin - (imgH / 2) * cos;
    page.drawImage(embeddedImg, {
      x,
      y,
      width: imgW,
      height: imgH,
      rotate: degrees(Number(angle) || 0),
      opacity: safeOpacity,
    });
  };

  for (const page of pages) {
    const { width, height } = page.getSize();
    if (layout === 'center') {
      drawCenteredAt(page, width / 2, height / 2);
    } else {
      const stepX = Math.max(imgW + 64, 170) * gapMult;
      const stepY = Math.max(imgH * 2.8, 145) * gapMult;
      let rowIndex = 0;
      for (let cy = -stepY * 0.25; cy <= height + stepY * 0.4; cy += stepY) {
        const offsetX = (rowIndex % 2) * (stepX * 0.5);
        for (let cx = -stepX * 0.25; cx <= width + stepX * 0.4; cx += stepX) {
          drawCenteredAt(page, cx + offsetX, cy);
        }
        rowIndex += 1;
      }
    }
  }

  doc.setProducer('极速离线办公箱');
  const outBytes = await doc.save({ useObjectStreams: true });
  return { bytes: outBytes, pageCount: pages.length };
}

/**
 * Helper: normalize any image file (JPG/PNG/WebP/BMP) to clean PNG or JPEG bytes via Canvas if needed.
 */
async function normalizeImageForPdf(item) {
  const nameLower = String(item.name || '').toLowerCase();
  const bytes = item.bytes;
  // Direct fast path for standard PNG/JPEG
  const isPng = bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47;
  const isJpg = bytes[0] === 0xff && bytes[1] === 0xd8;
  if (isPng) return { kind: 'png', bytes };
  if (isJpg && !nameLower.endsWith('.webp')) return { kind: 'jpg', bytes };

  // Convert WebP / other image formats via Image + Canvas
  const blob = new Blob([bytes]);
  const url = URL.createObjectURL(blob);
  try {
    const img = await new Promise((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error(`无法解析图片: ${item.name}`));
      el.src = url;
    });
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth || img.width;
    canvas.height = img.naturalHeight || img.height;
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0);
    const outBlob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/jpeg', 0.92));
    return { kind: 'jpg', bytes: new Uint8Array(await outBlob.arrayBuffer()) };
  } finally {
    URL.revokeObjectURL(url);
  }
}

/**
 * 4A. Combine JPG/PNG/WebP images into A4 / Auto PDF with margin & orientation.
 */
export async function imagesToPdf(items, options = {}, onProgress) {
  if (!items || !items.length) {
    throw new Error('请至少添加一张图片');
  }
  const {
    pageSize = 'a4-portrait',
    marginMm = 12,
    fitMode = 'contain',
  } = options;

  const doc = await PDFDocument.create();
  const marginPt = Math.max(0, Number(marginMm) || 0) * MM_TO_PT;

  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    onProgress?.(Math.round(((i + 0.5) / items.length) * 90), `正在嵌入图片: ${item.name}`);
    const normalized = await normalizeImageForPdf(item);
    const embedded = normalized.kind === 'png'
      ? await doc.embedPng(normalized.bytes)
      : await doc.embedJpg(normalized.bytes);

    const imgW = embedded.width;
    const imgH = embedded.height;

    let pageW;
    let pageH;
    if (pageSize === 'a4-landscape') {
      pageW = A4_HEIGHT;
      pageH = A4_WIDTH;
    } else if (pageSize === 'auto') {
      pageW = Math.max(100, imgW * 0.75 + marginPt * 2);
      pageH = Math.max(100, imgH * 0.75 + marginPt * 2);
    } else {
      pageW = A4_WIDTH;
      pageH = A4_HEIGHT;
    }

    const page = doc.addPage([pageW, pageH]);
    const availW = Math.max(20, pageW - marginPt * 2);
    const availH = Math.max(20, pageH - marginPt * 2);

    const scale = fitMode === 'cover'
      ? Math.max(availW / imgW, availH / imgH)
      : Math.min(availW / imgW, availH / imgH);

    const drawW = imgW * scale;
    const drawH = imgH * scale;
    const x = (pageW - drawW) / 2;
    const y = (pageH - drawH) / 2;

    page.drawImage(embedded, { x, y, width: drawW, height: drawH });
  }

  doc.setProducer('极速离线办公箱');
  onProgress?.(96, '正在保存 PDF...');
  const outBytes = await doc.save({ useObjectStreams: true });
  onProgress?.(100, '转换完成');
  return { bytes: outBytes, pageCount: items.length };
}

/**
 * 4B. Render PDF pages to high-DPI PNG images using bundled offline pdfjs-dist.
 */
export async function pdfToPngs(bytes, filename, options = {}, onProgress) {
  const { scale = 2.0, pageRange = '' } = options;
  const base = sanitizeFilename(stripExtension(filename));
  const loadingTask = pdfjsLib.getDocument({ data: bytes.slice(0), isEvalSupported: false });
  const pdf = await loadingTask.promise;
  const totalPages = pdf.numPages;
  const indices = parsePageRange(pageRange, totalPages);
  const pad = Math.max(2, String(totalPages).length);
  const results = [];

  for (let i = 0; i < indices.length; i++) {
    const pageNum = indices[i] + 1;
    onProgress?.(Math.round(((i + 0.5) / indices.length) * 95), `正在渲染第 ${pageNum}/${totalPages} 页...`);
    const page = await pdf.getPage(pageNum);
    const viewport = page.getViewport({ scale: Number(scale) || 2.0 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(viewport.width);
    canvas.height = Math.ceil(viewport.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({ canvasContext: ctx, viewport }).promise;
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
    const pngBytes = new Uint8Array(await blob.arrayBuffer());
    const dataUrl = canvas.toDataURL('image/png');
    results.push({
      name: `${base}_第${String(pageNum).padStart(pad, '0')}页.png`,
      pageNumber: pageNum,
      width: canvas.width,
      height: canvas.height,
      bytes: pngBytes,
      dataUrl,
    });
  }

  await pdf.destroy();
  onProgress?.(100, '导出完成');
  return { images: results, totalPages };
}

/**
 * 5. PDF Compress / Optimize & Metadata Privacy Cleaner.
 */
export async function optimizeAndCleanPdf(bytes, options = {}, onProgress) {
  const {
    mode = 'lossless', // 'lossless' | 'compress'
    cleanMetadata = true,
    jpegQuality = 0.65,
    renderScale = 1.5,
  } = options;

  const originalSize = bytes.byteLength;
  let outDoc;

  if (mode === 'compress') {
    const loadingTask = pdfjsLib.getDocument({ data: bytes.slice(0), isEvalSupported: false });
    const pdf = await loadingTask.promise;
    outDoc = await PDFDocument.create({ updateMetadata: !cleanMetadata });
    const total = pdf.numPages;

    for (let p = 1; p <= total; p++) {
      onProgress?.(Math.round((p / total) * 88), `正在压缩第 ${p}/${total} 页...`);
      const page = await pdf.getPage(p);
      const baseVp = page.getViewport({ scale: 1.0 });
      const renderVp = page.getViewport({ scale: Number(renderScale) || 1.5 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(renderVp.width);
      canvas.height = Math.ceil(renderVp.height);
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport: renderVp }).promise;

      const jpgBlob = await new Promise((resolve) =>
        canvas.toBlob(resolve, 'image/jpeg', Math.min(0.95, Math.max(0.2, Number(jpegQuality) || 0.65)))
      );
      const jpgBytes = new Uint8Array(await jpgBlob.arrayBuffer());
      const embedded = await outDoc.embedJpg(jpgBytes);
      const newPage = outDoc.addPage([baseVp.width, baseVp.height]);
      newPage.drawImage(embedded, { x: 0, y: 0, width: baseVp.width, height: baseVp.height });
    }
    await pdf.destroy();
  } else {
    onProgress?.(35, '正在重建无损精简 PDF 结构...');
    const src = await PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false });
    outDoc = await PDFDocument.create({ updateMetadata: !cleanMetadata });
    const indices = Array.from({ length: src.getPageCount() }, (_, i) => i);
    const copied = await outDoc.copyPages(src, indices);
    for (const p of copied) outDoc.addPage(p);

    if (!cleanMetadata) {
      if (src.getTitle()) outDoc.setTitle(src.getTitle());
      if (src.getAuthor()) outDoc.setAuthor(src.getAuthor());
      if (src.getSubject()) outDoc.setSubject(src.getSubject());
      if (src.getCreator()) outDoc.setCreator(src.getCreator());
    }
  }

  if (cleanMetadata) {
    // Strip info dictionary completely so ZERO identifying metadata survives in the saved PDF
    const infoDict = outDoc.getInfoDict();
    for (const key of ['Title', 'Author', 'Subject', 'Keywords', 'Creator', 'Producer', 'CreationDate', 'ModDate']) {
      try {
        infoDict.delete(PDFName.of(key));
      } catch {
        // ignore if absent
      }
    }
    try {
      delete outDoc.context.trailerInfo.Info;
    } catch {
      // ignore
    }
  }

  onProgress?.(94, '正在封装优化后的 PDF...');
  const outBytes = await outDoc.save({
    useObjectStreams: true,
    addDefaultPage: false,
    updateFieldAppearances: false,
    ...(cleanMetadata ? { updateMetadata: false } : {}),
  });
  const newSize = outBytes.byteLength;
  const savedPercent = originalSize > 0
    ? Number((((originalSize - newSize) / originalSize) * 100).toFixed(1))
    : 0;

  onProgress?.(100, '优化完成');
  return {
    bytes: outBytes,
    originalSize,
    newSize,
    savedPercent,
    cleanedMetadata: cleanMetadata,
  };
}

/**
 * Pack an array of { name, bytes } into a clean ZIP Uint8Array.
 */
export async function packFilesToZip(files, onProgress) {
  const zip = new JSZip();
  const usedNames = new Map();
  for (const f of files) {
    let fname = sanitizeFilename(f.name);
    if (usedNames.has(fname)) {
      const count = usedNames.get(fname) + 1;
      usedNames.set(fname, count);
      const dot = fname.lastIndexOf('.');
      fname = dot > 0 ? `${fname.slice(0, dot)}_${count}${fname.slice(dot)}` : `${fname}_${count}`;
    } else {
      usedNames.set(fname, 1);
    }
    zip.file(fname, f.bytes);
  }
  return zip.generateAsync(
    { type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } },
    (meta) => onProgress?.(Math.round(meta.percent), '正在打包 ZIP...')
  );
}
