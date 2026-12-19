import { ICONS } from './icons.js';
import { DICT, detectInitialLang, saveLang } from '../i18n.js';
import {
  FREE_BATCH_LIMIT,
  STORE_URL,
  activateLicense,
  checkBatchLimit,
  deactivateLicense,
  getLicenseState,
  getStoreUrl,
  isProUnlocked,
  isStoreUrlConfigured,
} from '../license.js';
import {
  formatBytes,
  imagesToPdf,
  inspectPdf,
  mergePdfs,
  optimizeAndCleanPdf,
  packFilesToZip,
  pdfToPngs,
  renderWatermarkPreview,
  splitPdf,
  watermarkPdf,
} from '../core/pdf-engine.js';
import {
  analyzeSplitGroups,
  mergeWorkbooks,
  readSpreadsheet,
  reconcileTables,
  splitWorkbookByColumn,
} from '../core/excel-engine.js';
import {
  createDemoExcelForSplit,
  createDemoExcelsForMerge,
  createDemoExcelsForReconcile,
  createDemoImagesForPdf,
  createDemoPdfForOptimize,
  createDemoPdfForSplit,
  createDemoPdfsForMerge,
  createDemoPdfsForWatermark,
} from '../core/demo-generator.js';

const TOOLS = [
  {
    id: 'pdf-merge',
    group: 'pdf',
    name: 'PDF 合并',
    hint: '拖拽排序 · 自定义页码范围',
    title: 'PDF 多文件合并',
    subtitle: '拖拽调整顺序，可为每个 PDF 单独指定合并页码范围（如 1-3, 5），纯本地毫秒合并。',
    icon: ICONS.merge,
  },
  {
    id: 'pdf-split',
    group: 'pdf',
    name: 'PDF 拆分提取',
    hint: '按范围 / 每N页 / 逐页ZIP',
    title: 'PDF 拆分与页码提取',
    subtitle: '支持按自定义页码分段、每 N 页均分或逐页拆分为独立 PDF 并一键打包 ZIP。',
    icon: ICONS.split,
  },
  {
    id: 'pdf-watermark',
    group: 'pdf',
    name: '批量中文水印',
    hint: '斜向平铺 · 全中文字体支持',
    title: 'PDF 批量斜向中文水印',
    subtitle: '完整支持中文汉字与符号，自定义透明度、旋转角度、字号颜色与平铺密度，实时预览效果。',
    icon: ICONS.watermark,
  },
  {
    id: 'pdf-images',
    group: 'pdf',
    name: '图片 ↔ PDF',
    hint: '图片转A4 / PDF转高清PNG',
    title: '图片转 A4 PDF & PDF 转高清 PNG',
    subtitle: '将多张 JPG/PNG 照片与凭证批量合成 A4 PDF，或将 PDF 逐页导出为超清 PNG 图片。',
    icon: ICONS.imagePdf,
  },
  {
    id: 'pdf-optimize',
    group: 'pdf',
    name: '压缩与隐私清理',
    hint: '体积压缩 · 抹除作者元数据',
    title: 'PDF 体积优化 & 元数据隐私清理',
    subtitle: '一键查看并彻底清除作者/软件/创建日期等隐私元数据，同时支持无损结构优化与图像深度压缩。',
    icon: ICONS.compress,
  },
  {
    id: 'excel-merge',
    group: 'excel',
    name: '多表智能合并',
    hint: '多文件多Sheet · 自动加来源列',
    title: 'Excel / CSV 多表智能合并',
    subtitle: '批量合并多个工作簿与多工作表为一个带样式汇总 .xlsx，自动归一化表头并添加「来源文件名」列。',
    icon: ICONS.excelMerge,
  },
  {
    id: 'excel-split',
    group: 'excel',
    name: '按列拆分多表',
    hint: '按部门/区域一键拆分ZIP',
    title: 'Excel 按列一键拆分为多个工作簿',
    subtitle: '选择「部门 / 区域 / 销售员」等分组列，自动拆分为多个带表头与汇总行的独立 .xlsx 并打包 ZIP。',
    icon: ICONS.excelSplit,
  },
  {
    id: 'excel-reconcile',
    group: 'excel',
    name: '两表对账查重',
    hint: '差异高亮 · 自动输出彩色报表',
    title: 'Excel 两表智能对账 / 查重对比',
    subtitle: '选择主键列（订单号/工号/姓名）秒级核对表 A 与表 B，自动查重并导出四色标注对账 .xlsx。',
    icon: ICONS.reconcile,
  },
];

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function triggerDownload(bytes, filename, mime = 'application/octet-stream') {
  const blob = new Blob([bytes], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }, 500);
}

async function readFilesAsBytes(fileList) {
  const arr = Array.from(fileList || []);
  const out = [];
  for (const f of arr) {
    const ab = await f.arrayBuffer();
    out.push({ name: f.name, bytes: new Uint8Array(ab), size: f.size });
  }
  return out;
}

export function mountApp(rootEl) {
  const state = {
    lang: detectInitialLang(),
    activeTool: 'pdf-merge',
    busy: false,
    progressPct: 0,
    progressText: '',
    proModalOpen: false,
    proModalReason: '',
    licenseInput: '',
    licenseFeedback: null,

    // Tool states
    pdfMerge: { files: [], result: null },
    pdfSplit: { file: null, mode: 'everyN', rangeText: '1-2; 3-4; 5-6', everyN: 2, result: null },
    pdfWatermark: {
      files: [],
      text: '仅供内部查阅 · 严禁外传',
      opacity: 0.22,
      angle: 35,
      fontSize: 28,
      color: '#475569',
      density: 'normal',
      layout: 'tiled',
      result: null,
    },
    pdfImages: {
      subTab: 'img2pdf', // 'img2pdf' | 'pdf2png'
      images: [],
      pageSize: 'a4-portrait',
      marginMm: 12,
      fitMode: 'contain',
      imgResult: null,
      pdfFile: null,
      pngScale: 2.0,
      pngRange: '',
      pngResult: null,
    },
    pdfOptimize: {
      files: [],
      mode: 'compress',
      cleanMetadata: true,
      jpegQuality: 0.6,
      renderScale: 1.4,
      result: null,
    },
    excelMerge: {
      files: [],
      includeAllSheets: true,
      addSourceFileCol: true,
      addSourceSheetCol: true,
      normalizeHeadersOpt: true,
      deduplicateRows: false,
      result: null,
    },
    excelSplit: {
      file: null,
      sheetIdx: 0,
      columnName: '',
      namePattern: 'prefix',
      addSummaryRow: true,
      result: null,
    },
    excelReconcile: {
      fileA: null,
      sheetIdxA: 0,
      fileB: null,
      sheetIdxB: 0,
      keyColumnA: '',
      keyColumnB: '',
      selectedCompareCols: [],
      ignoreCaseAndSpaces: true,
      numericTolerance: 0,
      filterStatus: 'all',
      result: null,
    },
  };

  let dragSrcIndex = null;

  // Toast notifications
  let toastRoot = document.querySelector('.toast-container');
  if (!toastRoot) {
    toastRoot = document.createElement('div');
    toastRoot.className = 'toast-container';
    document.body.appendChild(toastRoot);
  }

  function t() {
    return DICT[state.lang] || DICT.zh;
  }

  function showToast(msg, type = 'info') {
    // Cap visible toasts to 2 so rapid actions never obscure modals
    while (toastRoot.children.length >= 2) {
      toastRoot.firstElementChild?.remove();
    }
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    el.textContent = msg;
    toastRoot.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transition = 'opacity 0.2s ease';
      setTimeout(() => el.remove(), 220);
    }, 3000);
  }

  function openProModal(reason = '') {
    state.proModalOpen = true;
    state.proModalReason = reason;
    state.licenseFeedback = null;
    render();
  }

  function closeProModal() {
    state.proModalOpen = false;
    state.proModalReason = '';
    render();
  }

  function setProgress(pct, text) {
    state.progressPct = pct;
    state.progressText = text;
    const fill = rootEl.querySelector('.progress-bar-fill');
    const txt = rootEl.querySelector('.progress-status-text');
    if (fill) fill.style.width = `${pct}%`;
    if (txt) txt.textContent = text;
  }

  function enforceBatchOrPrompt(currentList, incomingCount) {
    const total = currentList.length + incomingCount;
    const check = checkBatchLimit(total);
    if (!check.allowed) {
      openProModal(check.reason);
      return false;
    }
    return true;
  }

  // ---- Demo Loaders ----
  async function loadDemoForActiveTool() {
    if (state.busy) return;
    state.busy = true;
    render();
    try {
      const id = state.activeTool;
      if (id === 'pdf-merge') {
        const demos = await createDemoPdfsForMerge();
        state.pdfMerge.files = [];
        for (const d of demos) {
          const info = await inspectPdf(d.bytes);
          state.pdfMerge.files.push({
            id: crypto.randomUUID ? crypto.randomUUID() : String(Math.random()),
            name: d.name,
            bytes: d.bytes,
            size: d.bytes.byteLength,
            pageCount: info.pageCount,
            pageRange: '',
          });
        }
        state.pdfMerge.result = null;
        showToast('已加载 3 份中文示例 PDF，可拖拽排序或直接合并', 'success');
      } else if (id === 'pdf-split') {
        const d = await createDemoPdfForSplit();
        const info = await inspectPdf(d.bytes);
        state.pdfSplit.file = { name: d.name, bytes: d.bytes, size: d.bytes.byteLength, pageCount: info.pageCount };
        state.pdfSplit.result = null;
        showToast('已加载 6 页中文白皮书示例 PDF', 'success');
      } else if (id === 'pdf-watermark') {
        const demos = await createDemoPdfsForWatermark();
        state.pdfWatermark.files = [];
        for (const d of demos) {
          const info = await inspectPdf(d.bytes);
          state.pdfWatermark.files.push({ name: d.name, bytes: d.bytes, size: d.bytes.byteLength, pageCount: info.pageCount });
        }
        state.pdfWatermark.result = null;
        showToast('已加载 2 份示例 PDF，可直接体验中文斜向水印', 'success');
      } else if (id === 'pdf-images') {
        if (state.pdfImages.subTab === 'img2pdf') {
          const imgs = await createDemoImagesForPdf();
          state.pdfImages.images = imgs.map((im) => ({
            id: crypto.randomUUID ? crypto.randomUUID() : String(Math.random()),
            name: im.name,
            bytes: im.bytes,
            size: im.bytes.byteLength,
          }));
          state.pdfImages.imgResult = null;
          showToast('已加载 3 张示例凭证图片，点击合成 A4 PDF', 'success');
        } else {
          const d = await createDemoPdfForSplit();
          const info = await inspectPdf(d.bytes);
          state.pdfImages.pdfFile = { name: d.name, bytes: d.bytes, size: d.bytes.byteLength, pageCount: info.pageCount };
          state.pdfImages.pngRange = '1-3';
          state.pdfImages.pngResult = null;
          showToast('已加载 6 页示例 PDF（默认预览转换第 1-3 页）', 'success');
        }
      } else if (id === 'pdf-optimize') {
        const d = await createDemoPdfForOptimize();
        const info = await inspectPdf(d.bytes);
        state.pdfOptimize.files = [{ name: d.name, bytes: d.bytes, size: d.bytes.byteLength, pageCount: info.pageCount, metadata: info.metadata }];
        state.pdfOptimize.result = null;
        showToast('已加载含作者/软件元数据的示例 PDF，可查看隐私字段并清理压缩', 'success');
      } else if (id === 'excel-merge') {
        const demos = await createDemoExcelsForMerge();
        state.excelMerge.files = demos.map((d) => ({
          ...readSpreadsheet(d.bytes, d.name),
          size: d.bytes.byteLength,
        }));
        state.excelMerge.result = null;
        showToast('已加载 3 份大区销售明细表（含多 Sheet 与表头空格差异）', 'success');
      } else if (id === 'excel-split') {
        const d = await createDemoExcelForSplit();
        const parsed = readSpreadsheet(d.bytes, d.name);
        state.excelSplit.file = { ...parsed, size: d.bytes.byteLength };
        state.excelSplit.sheetIdx = 0;
        const firstSheet = parsed.sheets[0];
        state.excelSplit.columnName = firstSheet?.headers.includes('所属区域')
          ? '所属区域'
          : firstSheet?.headers[0] || '';
        state.excelSplit.result = null;
        showToast('已加载 16 条全国销售总台账，已自动选中「所属区域」列', 'success');
      } else if (id === 'excel-reconcile') {
        const { tableA, tableB } = await createDemoExcelsForReconcile();
        state.excelReconcile.fileA = { ...readSpreadsheet(tableA.bytes, tableA.name), size: tableA.bytes.byteLength };
        state.excelReconcile.fileB = { ...readSpreadsheet(tableB.bytes, tableB.name), size: tableB.bytes.byteLength };
        state.excelReconcile.sheetIdxA = 0;
        state.excelReconcile.sheetIdxB = 0;
        autoMatchReconcileColumns();
        state.excelReconcile.result = null;
        showToast('已加载 ERP 账单 vs 银行回款示例表（含差额、漏单与重复主键）', 'success');
      }
    } catch (err) {
      showToast(`加载示例失败: ${err.message}`, 'error');
    } finally {
      state.busy = false;
      render();
    }
  }

  function autoMatchReconcileColumns() {
    const sA = state.excelReconcile.fileA?.sheets?.[state.excelReconcile.sheetIdxA];
    const sB = state.excelReconcile.fileB?.sheets?.[state.excelReconcile.sheetIdxB];
    if (!sA || !sB) return;
    const common = sA.headers.filter((h) => sB.headers.includes(h));
    const preferredKey = common.find((h) => /订单|单号|工号|发票|编号|姓名|ID/i.test(h)) || common[0] || sA.headers[0] || '';
    state.excelReconcile.keyColumnA = preferredKey;
    state.excelReconcile.keyColumnB = sB.headers.includes(preferredKey) ? preferredKey : (sB.headers[0] || '');
    state.excelReconcile.selectedCompareCols = common.filter((h) => h !== preferredKey);
  }

  // ---- Execute Handlers ----
  async function executeActiveTool() {
    if (state.busy) return;
    const t0 = performance.now();
    state.busy = true;
    state.progressPct = 5;
    state.progressText = '正在本地处理...';
    render();

    try {
      const id = state.activeTool;

      if (id === 'pdf-merge') {
        const list = state.pdfMerge.files;
        const limitCheck = checkBatchLimit(list.length);
        if (!limitCheck.allowed) {
          openProModal(limitCheck.reason);
          return;
        }
        const res = await mergePdfs(list, setProgress);
        state.pdfMerge.result = {
          ...res,
          filename: `合并文档_${list.length}个文件_${res.totalPages}页.pdf`,
          elapsedMs: Math.round(performance.now() - t0),
        };
        showToast(`PDF 合并完成，共 ${res.totalPages} 页！`, 'success');
      } else if (id === 'pdf-split') {
        const f = state.pdfSplit.file;
        if (!f) throw new Error('请先上传一个 PDF 文件');
        const res = await splitPdf(f.bytes, f.name, {
          mode: state.pdfSplit.mode,
          rangeText: state.pdfSplit.rangeText,
          everyN: state.pdfSplit.everyN,
        }, setProgress);
        state.pdfSplit.result = {
          ...res,
          elapsedMs: Math.round(performance.now() - t0),
        };
        showToast(`拆分完成，共生成 ${res.files.length} 个 PDF 文件！`, 'success');
      } else if (id === 'pdf-watermark') {
        const list = state.pdfWatermark.files;
        if (!list.length) throw new Error('请至少上传一个 PDF 文件');
        const limitCheck = checkBatchLimit(list.length);
        if (!limitCheck.allowed) {
          openProModal(limitCheck.reason);
          return;
        }
        const outFiles = [];
        for (let i = 0; i < list.length; i++) {
          setProgress(Math.round(((i + 0.3) / list.length) * 90), `正在添加水印: ${list[i].name}`);
          const r = await watermarkPdf(list[i].bytes, {
            text: state.pdfWatermark.text,
            opacity: state.pdfWatermark.opacity,
            angle: state.pdfWatermark.angle,
            fontSize: state.pdfWatermark.fontSize,
            color: state.pdfWatermark.color,
            density: state.pdfWatermark.density,
            layout: state.pdfWatermark.layout,
          });
          outFiles.push({
            name: list[i].name.replace(/\.pdf$/i, '') + '_已加水印.pdf',
            bytes: r.bytes,
            pageCount: r.pageCount,
          });
        }
        setProgress(100, '水印处理完成');
        state.pdfWatermark.result = {
          files: outFiles,
          elapsedMs: Math.round(performance.now() - t0),
        };
        showToast(`已为 ${outFiles.length} 个 PDF 添加斜向中文水印！`, 'success');
      } else if (id === 'pdf-images') {
        if (state.pdfImages.subTab === 'img2pdf') {
          const list = state.pdfImages.images;
          if (!list.length) throw new Error('请至少上传一张 JPG / PNG 图片');
          const limitCheck = checkBatchLimit(list.length);
          if (!limitCheck.allowed) {
            openProModal(limitCheck.reason);
            return;
          }
          const res = await imagesToPdf(list, {
            pageSize: state.pdfImages.pageSize,
            marginMm: state.pdfImages.marginMm,
            fitMode: state.pdfImages.fitMode,
          }, setProgress);
          state.pdfImages.imgResult = {
            ...res,
            filename: `图片合成PDF_${res.pageCount}页.pdf`,
            elapsedMs: Math.round(performance.now() - t0),
          };
          showToast(`已将 ${res.pageCount} 张图片合成为 PDF！`, 'success');
        } else {
          const f = state.pdfImages.pdfFile;
          if (!f) throw new Error('请先上传要转换为图片的 PDF 文件');
          const res = await pdfToPngs(f.bytes, f.name, {
            scale: state.pdfImages.pngScale,
            pageRange: state.pdfImages.pngRange,
          }, setProgress);
          state.pdfImages.pngResult = {
            ...res,
            elapsedMs: Math.round(performance.now() - t0),
          };
          showToast(`成功导出 ${res.images.length} 张高清 PNG 图片！`, 'success');
        }
      } else if (id === 'pdf-optimize') {
        const list = state.pdfOptimize.files;
        if (!list.length) throw new Error('请至少上传一个 PDF 文件');
        const limitCheck = checkBatchLimit(list.length);
        if (!limitCheck.allowed) {
          openProModal(limitCheck.reason);
          return;
        }
        const outFiles = [];
        for (let i = 0; i < list.length; i++) {
          const r = await optimizeAndCleanPdf(list[i].bytes, {
            mode: state.pdfOptimize.mode,
            cleanMetadata: state.pdfOptimize.cleanMetadata,
            jpegQuality: state.pdfOptimize.jpegQuality,
            renderScale: state.pdfOptimize.renderScale,
          }, (p, msg) => setProgress(Math.round(((i + p / 100) / list.length) * 100), msg));
          const postMeta = await inspectPdf(r.bytes);
          outFiles.push({
            name: list[i].name.replace(/\.pdf$/i, '') + '_已优化.pdf',
            ...r,
            afterMetadata: postMeta.metadata,
          });
        }
        state.pdfOptimize.result = {
          files: outFiles,
          elapsedMs: Math.round(performance.now() - t0),
        };
        showToast('PDF 压缩优化与隐私清理已完成！', 'success');
      } else if (id === 'excel-merge') {
        const list = state.excelMerge.files;
        if (!list.length) throw new Error('请至少上传一个 Excel / CSV 文件');
        const limitCheck = checkBatchLimit(list.length);
        if (!limitCheck.allowed) {
          openProModal(limitCheck.reason);
          return;
        }
        const res = await mergeWorkbooks(list, {
          includeAllSheets: state.excelMerge.includeAllSheets,
          addSourceFileCol: state.excelMerge.addSourceFileCol,
          addSourceSheetCol: state.excelMerge.addSourceSheetCol,
          normalizeHeadersOpt: state.excelMerge.normalizeHeadersOpt,
          deduplicateRows: state.excelMerge.deduplicateRows,
        }, setProgress);
        state.excelMerge.result = {
          ...res,
          filename: `多表智能合并_${res.sourceCount}文件_${res.totalRows}行.xlsx`,
          elapsedMs: Math.round(performance.now() - t0),
        };
        showToast(`成功合并 ${res.sourceCount} 个文件共 ${res.totalRows} 行数据！`, 'success');
      } else if (id === 'excel-split') {
        const f = state.excelSplit.file;
        if (!f) throw new Error('请先上传一个 Excel / CSV 文件');
        const sheet = f.sheets[state.excelSplit.sheetIdx];
        const res = await splitWorkbookByColumn(sheet, f.filename, {
          columnName: state.excelSplit.columnName,
          namePattern: state.excelSplit.namePattern,
          addSummaryRow: state.excelSplit.addSummaryRow,
        }, setProgress);
        state.excelSplit.result = {
          ...res,
          elapsedMs: Math.round(performance.now() - t0),
        };
        showToast(`已按「${state.excelSplit.columnName}」拆分为 ${res.totalGroups} 个格式化工作簿！`, 'success');
      } else if (id === 'excel-reconcile') {
        const sA = state.excelReconcile.fileA?.sheets?.[state.excelReconcile.sheetIdxA];
        const sB = state.excelReconcile.fileB?.sheets?.[state.excelReconcile.sheetIdxB];
        if (!sA || !sB) throw new Error('请同时上传表 A 和表 B');
        const compareCols = state.excelReconcile.selectedCompareCols.map((c) => ({ colA: c, colB: c, label: c }));
        const res = await reconcileTables(sA, sB, {
          keyColumnA: state.excelReconcile.keyColumnA,
          keyColumnB: state.excelReconcile.keyColumnB,
          compareColumns: compareCols,
          ignoreCaseAndSpaces: state.excelReconcile.ignoreCaseAndSpaces,
          numericTolerance: state.excelReconcile.numericTolerance,
          labelA: state.excelReconcile.fileA.filename,
          labelB: state.excelReconcile.fileB.filename,
        }, setProgress);
        state.excelReconcile.result = {
          ...res,
          filename: `两表对账报表_${res.summary.diff}差异_${res.summary.onlyA + res.summary.onlyB}单边.xlsx`,
          elapsedMs: Math.round(performance.now() - t0),
        };
        state.excelReconcile.filterStatus = 'all';
        showToast(`对账完成！一致 ${res.summary.match} 条，差异 ${res.summary.diff} 条，单边 ${res.summary.onlyA + res.summary.onlyB} 条`, 'success');
      }
    } catch (err) {
      showToast(err.message || '处理过程中发生错误', 'error');
    } finally {
      state.busy = false;
      render();
    }
  }

  async function downloadBatchZip(files, zipName) {
    if (!isProUnlocked() && files.length > FREE_BATCH_LIMIT) {
      openProModal(`批量打包超过 ${FREE_BATCH_LIMIT} 个文件的完整 ZIP 为专业版功能（当前共 ${files.length} 个结果文件）。激活专业版后即可一键打包全部文件，免费版可先逐个下载前 ${FREE_BATCH_LIMIT} 个体验！`);
      return;
    }
    try {
      const zipBytes = await packFilesToZip(files);
      triggerDownload(zipBytes, zipName, 'application/zip');
      showToast(`已导出 ZIP 压缩包（共 ${files.length} 个文件）`, 'success');
    } catch (err) {
      showToast(`打包 ZIP 失败: ${err.message}`, 'error');
    }
  }

  // ---- Render Helpers ----
  function renderSidebar() {
    const lic = getLicenseState();
    const tr = t();
    const pdfTools = TOOLS.filter((it) => it.group === 'pdf');
    const excelTools = TOOLS.filter((it) => it.group === 'excel');
    const storeUrl = getStoreUrl();

    return `
      <aside class="sidebar">
        <div class="brand-lockup">
          <div class="brand-logo">${ICONS.logo}</div>
          <div>
            <div class="brand-title" data-testid="brand-title">${escapeHtml(tr.brandName)}</div>
            <div class="brand-sub"><span class="brand-dot"></span>${escapeHtml(tr.brandSub)}</div>
          </div>
        </div>

        <div class="nav-group">
          <div class="nav-group-label"><span class="group-pip pdf"></span>${escapeHtml(tr.groupPdf)}</div>
          ${pdfTools.map((it) => {
            const tm = tr.tools[it.id] || it;
            return `
            <button class="nav-item ${state.activeTool === it.id ? 'active' : ''}" data-tool="${it.id}" data-testid="nav-${it.id}">
              <span class="nav-icon">${it.icon}</span>
              <span class="nav-text">
                <span class="nav-name">${escapeHtml(tm.name)}</span>
                <span class="nav-hint">${escapeHtml(tm.hint)}</span>
              </span>
            </button>
          `;
          }).join('')}
        </div>

        <div class="nav-group">
          <div class="nav-group-label"><span class="group-pip excel"></span>${escapeHtml(tr.groupExcel)}</div>
          ${excelTools.map((it) => {
            const tm = tr.tools[it.id] || it;
            return `
            <button class="nav-item ${state.activeTool === it.id ? 'active excel-active' : ''}" data-tool="${it.id}" data-testid="nav-${it.id}">
              <span class="nav-icon">${it.icon}</span>
              <span class="nav-text">
                <span class="nav-name">${escapeHtml(tm.name)}</span>
                <span class="nav-hint">${escapeHtml(tm.hint)}</span>
              </span>
            </button>
          `;
          }).join('')}
        </div>

        <div class="sidebar-footer">
          <div class="edition-card ${lic.isPro ? 'pro' : ''}" data-testid="edition-status-card">
            <div class="edition-badge-row">
              <span class="edition-pill ${lic.isPro ? 'pro' : 'free'}" data-testid="edition-badge">
                ${lic.isPro ? escapeHtml(tr.badgePro) : escapeHtml(tr.badgeFree)}
              </span>
              ${lic.isPro && lic.keyId ? `<span style="font-size:11px;color:#94A3B8;font-family:var(--font-mono)">#${escapeHtml(lic.keyId)}</span>` : ''}
            </div>
            <p class="edition-desc">
              ${lic.isPro ? escapeHtml(tr.descPro) : escapeHtml(tr.descFree(FREE_BATCH_LIMIT))}
            </p>
            ${lic.isPro
              ? (!lic.builtInPro ? `<button class="btn-sidebar-ghost" id="btn-open-pro-modal" data-testid="btn-open-pro-modal">${escapeHtml(tr.btnManagePro)}</button>` : `<div style="font-size:11.5px;color:#6EE7B7;font-weight:600">${escapeHtml(tr.builtInProNote)}</div>`)
              : `<button class="btn-sidebar-cta" id="btn-open-pro-modal" data-testid="btn-open-pro-modal">${ICONS.crown} ${escapeHtml(tr.btnUnlockPro)}</button>`}
          </div>
          ${!lic.builtInPro ? `
            <a class="btn-sidebar-ghost" href="${escapeHtml(storeUrl)}" target="_blank" rel="noopener noreferrer" data-testid="link-desktop-pro" id="link-desktop-pro">
              ${ICONS.desktop} ${escapeHtml(tr.linkDesktopPro)}
            </a>
          ` : ''}
        </div>
      </aside>
    `;
  }

  function renderLimitBar(count) {
    const pro = isProUnlocked();
    const tr = t();
    if (pro) {
      return `<div class="limit-bar pro"><span>${tr.limitBarPro(count)}</span><span>${escapeHtml(tr.limitBarProRight)}</span></div>`;
    }
    return `
      <div class="limit-bar">
        <span>${tr.limitBarFree(count, FREE_BATCH_LIMIT)}</span>
        <button class="btn btn-sm btn-secondary" data-action="open-pro">${escapeHtml(tr.limitBarUpgrade)}</button>
      </div>
    `;
  }

  function renderProgress() {
    if (!state.busy) return '';
    return `
      <div style="margin-top:12px">
        <div style="display:flex;justify-content:space-between;font-size:12.5px;color:var(--text-secondary)">
          <span class="progress-status-text">${escapeHtml(state.progressText)}</span>
          <span>${state.progressPct}%</span>
        </div>
        <div class="progress-bar-wrap"><div class="progress-bar-fill" style="width:${state.progressPct}%"></div></div>
      </div>
    `;
  }

  // ---- Individual Tool Views ----
  function renderPdfMerge() {
    const s = state.pdfMerge;
    const tr = t();
    return `
      <div class="card">
        <div class="dropzone" data-drop="pdf-merge">
          <input type="file" accept=".pdf,application/pdf" multiple data-input="pdf-merge" />
          <div class="dropzone-icon">${ICONS.upload}</div>
          <div class="dropzone-title">${escapeHtml(tr.dropPdfMergeTitle)}</div>
          <div class="dropzone-sub">${escapeHtml(tr.dropPdfMergeSub)}</div>
        </div>
        ${renderLimitBar(s.files.length)}

        ${s.files.length ? `
          <div class="file-list" id="merge-file-list">
            ${s.files.map((f, idx) => `
              <div class="file-item draggable" draggable="true" data-drag-idx="${idx}" data-drag-list="pdf-merge">
                <span class="file-grip">${ICONS.grip}</span>
                <span class="file-badge pdf">PDF</span>
                <div class="file-info">
                  <div class="file-name">${escapeHtml(f.name)}</div>
                  <div class="file-meta">共 ${f.pageCount} 页 · ${formatBytes(f.size)}</div>
                </div>
                <input class="file-range-input" type="text" value="${escapeHtml(f.pageRange)}" placeholder="全部页 (如 1-2)" data-merge-range="${idx}" title="自定义提取页码范围，留空合并全部" />
                <div class="file-actions">
                  <button class="btn-icon" data-move="pdf-merge:${idx}:-1" ${idx === 0 ? 'disabled' : ''} title="上移">${ICONS.arrowUp}</button>
                  <button class="btn-icon" data-move="pdf-merge:${idx}:1" ${idx === s.files.length - 1 ? 'disabled' : ''} title="下移">${ICONS.arrowDown}</button>
                  <button class="btn-icon" data-remove="pdf-merge:${idx}" title="移除">${ICONS.trash}</button>
                </div>
              </div>
            `).join('')}
          </div>
        ` : ''}

        <div style="display:flex;justify-content:space-between;align-items:center;margin-top:18px;gap:10px;flex-wrap:wrap">
          <button class="btn btn-secondary" data-clear="pdf-merge" ${!s.files.length ? 'disabled' : ''}>${escapeHtml(tr.btnClear)}</button>
          <button class="btn btn-primary btn-lg" id="btn-execute" data-testid="btn-execute" ${!s.files.length || state.busy ? 'disabled' : ''}>
            ${ICONS.merge} ${escapeHtml(tr.execPdfMerge)}
          </button>
        </div>
        ${renderProgress()}
      </div>

      ${s.result ? `
        <div class="result-box" data-testid="result-box">
          <div>
            <div class="result-title">${ICONS.check} PDF 合并成功：${escapeHtml(s.result.filename)}</div>
            <div class="result-meta">共合并 ${s.result.sourceCount} 个文件 · 总计 ${s.result.totalPages} 页 · 输出大小 ${formatBytes(s.result.bytes.byteLength)} · 本地耗时 ${s.result.elapsedMs} ms · 0 字节上传</div>
          </div>
          <button class="btn btn-excel" data-download="pdf-merge" data-testid="btn-download-result">${ICONS.download} 下载合并后的 PDF</button>
        </div>
      ` : ''}
    `;
  }

  function renderPdfSplit() {
    const s = state.pdfSplit;
    const pro = isProUnlocked();
    return `
      <div class="grid-2">
        <div class="card">
          <div class="card-header"><h3 class="card-title">1. 选择要拆分的 PDF</h3></div>
          <div class="dropzone" data-drop="pdf-split">
            <input type="file" accept=".pdf,application/pdf" data-input="pdf-split" />
            <div class="dropzone-icon">${ICONS.upload}</div>
            <div class="dropzone-title">${s.file ? escapeHtml(s.file.name) : '点击或拖入单个 PDF 文件'}</div>
            <div class="dropzone-sub">${s.file ? `共 ${s.file.pageCount} 页 · ${formatBytes(s.file.size)}（点击可重新选择）` : '支持百页以上大文档，纯本地秒级拆分'}</div>
          </div>
        </div>

        <div class="card">
          <div class="card-header"><h3 class="card-title">2. 拆分规则设置</h3></div>
          <div class="seg-tabs">
            <button class="seg-tab ${s.mode === 'range' ? 'active' : ''}" data-split-mode="range">按页码范围</button>
            <button class="seg-tab ${s.mode === 'everyN' ? 'active' : ''}" data-split-mode="everyN">每 N 页拆分</button>
            <button class="seg-tab ${s.mode === 'single' ? 'active' : ''}" data-split-mode="single">逐页拆分</button>
          </div>

          ${s.mode === 'range' ? `
            <div class="form-group">
              <label class="form-label">页码范围（用分号 ; 分隔多段）</label>
              <input class="form-input" id="split-range-input" value="${escapeHtml(s.rangeText)}" placeholder="示例：1-2; 3-5; 6" />
              <div style="font-size:12px;color:var(--text-muted);margin-top:5px">单段如 <code>1-3, 5</code> 提取为 1 个 PDF；多段如 <code>1-2; 3-4; 5-6</code> 拆成多个 PDF。</div>
            </div>
          ` : s.mode === 'everyN' ? `
            <div class="form-group">
              <label class="form-label">每多少页拆分为一个独立 PDF</label>
              <input class="form-input" type="number" min="1" max="500" id="split-everyn-input" value="${s.everyN}" />
              ${s.file ? `<div style="font-size:12px;color:var(--text-muted);margin-top:5px">当前共 ${s.file.pageCount} 页，预计拆分为 <strong>${Math.ceil(s.file.pageCount / Math.max(1, s.everyN))}</strong> 个文件</div>` : ''}
            </div>
          ` : `
            <div class="form-group">
              <div style="font-size:13px;color:var(--text-secondary);background:var(--bg-subtle);padding:12px;border-radius:8px;border:1px solid var(--border)">
                将文档中的每一页都提取为独立 PDF 文件${s.file ? `（预计生成 <strong>${s.file.pageCount}</strong> 个文件）` : ''}，并支持一键打包为 ZIP。
              </div>
            </div>
          `}

          <button class="btn btn-primary btn-lg" style="width:100%" id="btn-execute" data-testid="btn-execute" ${!s.file || state.busy ? 'disabled' : ''}>
            ${ICONS.split} 开始拆分 PDF
          </button>
          ${renderProgress()}
        </div>
      </div>

      ${s.result ? `
        <div class="card" data-testid="result-box">
          <div class="result-box" style="margin-bottom:14px">
            <div>
              <div class="result-title">${ICONS.check} 拆分完成：共生成 ${s.result.files.length} 个 PDF</div>
              <div class="result-meta">原文档共 ${s.result.totalPages} 页 · 本地耗时 ${s.result.elapsedMs} ms</div>
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap">
              ${s.result.files.length === 1
                ? `<button class="btn btn-excel" data-download-split="0" data-testid="btn-download-result">${ICONS.download} 下载 PDF</button>`
                : `<button class="btn btn-excel" data-download-split-zip="1" data-testid="btn-download-result">${ICONS.download} ${!pro && s.result.files.length > FREE_BATCH_LIMIT ? '打包全部为 ZIP (专业版)' : `打包全部 ${s.result.files.length} 个为 ZIP`}</button>`}
            </div>
          </div>
          <div class="file-list">
            ${s.result.files.map((f, i) => `
              <div class="file-item">
                <span class="file-badge pdf">PDF</span>
                <div class="file-info">
                  <div class="file-name">${escapeHtml(f.name)}</div>
                  <div class="file-meta">${escapeHtml(f.pagesLabel)} · ${f.pageCount} 页 · ${formatBytes(f.bytes.byteLength)}</div>
                </div>
                <button class="btn btn-sm btn-secondary" data-download-split="${i}">${ICONS.download} 单独下载</button>
              </div>
            `).join('')}
          </div>
        </div>
      ` : ''}
    `;
  }

  function renderPdfWatermark() {
    const s = state.pdfWatermark;
    const swatches = ['#475569', '#DC2626', '#2563EB', '#059669', '#7C3AED', '#0F172A'];
    return `
      <div class="grid-2">
        <div class="card">
          <div class="card-header"><h3 class="card-title">1. 添加 PDF 文件与水印参数</h3></div>
          <div class="dropzone compact" data-drop="pdf-watermark">
            <input type="file" accept=".pdf,application/pdf" multiple data-input="pdf-watermark" />
            <div class="dropzone-icon">${ICONS.upload}</div>
            <div class="dropzone-title">点击或拖入 PDF（支持批量）</div>
            <div class="dropzone-sub">全中文字体矢量高清渲染，零乱码，不破坏原文件排版</div>
          </div>
          ${renderLimitBar(s.files.length)}

          ${s.files.length ? `
            <div class="file-list" style="margin-bottom:16px">
              ${s.files.map((f, idx) => `
                <div class="file-item">
                  <span class="file-badge pdf">PDF</span>
                  <div class="file-info">
                    <div class="file-name">${escapeHtml(f.name)}</div>
                    <div class="file-meta">${f.pageCount} 页 · ${formatBytes(f.size)}</div>
                  </div>
                  <button class="btn-icon" data-remove="pdf-watermark:${idx}">${ICONS.trash}</button>
                </div>
              `).join('')}
            </div>
          ` : '<div style="height:14px"></div>'}

          <div class="form-group">
            <label class="form-label">水印文字（支持中文、数字、日期与符号）</label>
            <input class="form-input" id="wm-text" value="${escapeHtml(s.text)}" placeholder="例如：仅供内部查阅 · 严禁外传" />
          </div>

          <div class="form-row">
            <div class="form-group">
              <label class="form-label"><span>透明度</span><span class="form-label-val" id="wm-opacity-val">${Math.round(s.opacity * 100)}%</span></label>
              <input class="form-range" type="range" id="wm-opacity" min="0.06" max="0.75" step="0.02" value="${s.opacity}" />
            </div>
            <div class="form-group">
              <label class="form-label"><span>旋转角度</span><span class="form-label-val" id="wm-angle-val">${s.angle}°</span></label>
              <input class="form-range" type="range" id="wm-angle" min="-60" max="60" step="5" value="${s.angle}" />
            </div>
          </div>

          <div class="form-row">
            <div class="form-group">
              <label class="form-label"><span>字号大小</span><span class="form-label-val" id="wm-size-val">${s.fontSize} pt</span></label>
              <input class="form-range" type="range" id="wm-size" min="14" max="64" step="2" value="${s.fontSize}" />
            </div>
            <div class="form-group">
              <label class="form-label">排列模式</label>
              <select class="form-select" id="wm-layout">
                <option value="tiled" ${s.layout === 'tiled' ? 'selected' : ''}>全页斜向平铺</option>
                <option value="center" ${s.layout === 'center' ? 'selected' : ''}>页面居中单个水印</option>
              </select>
            </div>
          </div>

          <div class="form-row">
            <div class="form-group">
              <label class="form-label">平铺密度</label>
              <select class="form-select" id="wm-density" ${s.layout === 'center' ? 'disabled' : ''}>
                <option value="sparse" ${s.density === 'sparse' ? 'selected' : ''}>稀疏</option>
                <option value="normal" ${s.density === 'normal' ? 'selected' : ''}>标准（推荐）</option>
                <option value="dense" ${s.density === 'dense' ? 'selected' : ''}>密集防盗</option>
              </select>
            </div>
            <div class="form-group">
              <label class="form-label">水印颜色</label>
              <div class="color-swatches">
                ${swatches.map((hex) => `<button type="button" class="swatch-btn ${s.color.toLowerCase() === hex.toLowerCase() ? 'active' : ''}" style="background:${hex}" data-wm-color="${hex}"></button>`).join('')}
                <input type="color" id="wm-color-picker" value="${s.color}" style="width:28px;height:28px;border:none;background:none;cursor:pointer" />
              </div>
            </div>
          </div>

          <button class="btn btn-primary btn-lg" style="width:100%" id="btn-execute" data-testid="btn-execute" ${!s.files.length || state.busy ? 'disabled' : ''}>
            ${ICONS.watermark} 批量添加中文水印
          </button>
          ${renderProgress()}
        </div>

        <div class="card">
          <div class="card-header"><h3 class="card-title">2. 实时 A4 水印效果预览</h3></div>
          <div class="wm-preview-wrap">
            <canvas class="wm-preview-canvas" id="wm-preview-canvas"></canvas>
            <div style="font-size:12px;color:var(--text-secondary)">拖动左侧滑块即可实时观察平铺角度与透明度效果</div>
          </div>
        </div>
      </div>

      ${s.result ? `
        <div class="card" data-testid="result-box">
          <div class="result-box" style="margin-bottom:12px">
            <div>
              <div class="result-title">${ICONS.check} 中文水印添加完成（${s.result.files.length} 个文件）</div>
              <div class="result-meta">文字：「${escapeHtml(s.text)}」 · 本地耗时 ${s.result.elapsedMs} ms</div>
            </div>
            <div style="display:flex;gap:8px">
              ${s.result.files.length === 1
                ? `<button class="btn btn-excel" data-download-wm="0" data-testid="btn-download-result">${ICONS.download} 下载加水印 PDF</button>`
                : `<button class="btn btn-excel" data-download-wm-zip="1" data-testid="btn-download-result">${ICONS.download} 打包全部为 ZIP</button>`}
            </div>
          </div>
          <div class="file-list">
            ${s.result.files.map((f, i) => `
              <div class="file-item">
                <span class="file-badge pdf">PDF</span>
                <div class="file-info">
                  <div class="file-name">${escapeHtml(f.name)}</div>
                  <div class="file-meta">${f.pageCount} 页 · ${formatBytes(f.bytes.byteLength)}</div>
                </div>
                <button class="btn btn-sm btn-secondary" data-download-wm="${i}">${ICONS.download} 下载</button>
              </div>
            `).join('')}
          </div>
        </div>
      ` : ''}
    `;
  }

  function renderPdfImages() {
    const s = state.pdfImages;
    return `
      <div class="card">
        <div class="seg-tabs">
          <button class="seg-tab ${s.subTab === 'img2pdf' ? 'active' : ''}" data-img-subtab="img2pdf" data-testid="tab-img2pdf">图片批量转 A4 PDF</button>
          <button class="seg-tab ${s.subTab === 'pdf2png' ? 'active' : ''}" data-img-subtab="pdf2png" data-testid="tab-pdf2png">PDF 逐页转高清 PNG</button>
        </div>

        ${s.subTab === 'img2pdf' ? `
          <div class="grid-2">
            <div>
              <div class="dropzone" data-drop="img2pdf">
                <input type="file" accept="image/jpeg,image/png,image/webp" multiple data-input="img2pdf" />
                <div class="dropzone-icon">${ICONS.upload}</div>
                <div class="dropzone-title">选择或拖入 JPG / PNG / WebP 图片</div>
                <div class="dropzone-sub">支持报销单、扫描件、PPT 截图批量合成规范 A4 PDF</div>
              </div>
              ${renderLimitBar(s.images.length)}
              ${s.images.length ? `
                <div class="file-list">
                  ${s.images.map((im, idx) => `
                    <div class="file-item draggable" draggable="true" data-drag-idx="${idx}" data-drag-list="img2pdf">
                      <span class="file-grip">${ICONS.grip}</span>
                      <span class="file-badge img">IMG</span>
                      <div class="file-info">
                        <div class="file-name">${escapeHtml(im.name)}</div>
                        <div class="file-meta">${formatBytes(im.size)}</div>
                      </div>
                      <div class="file-actions">
                        <button class="btn-icon" data-move="img2pdf:${idx}:-1" ${idx === 0 ? 'disabled' : ''}>${ICONS.arrowUp}</button>
                        <button class="btn-icon" data-move="img2pdf:${idx}:1" ${idx === s.images.length - 1 ? 'disabled' : ''}>${ICONS.arrowDown}</button>
                        <button class="btn-icon" data-remove="img2pdf:${idx}">${ICONS.trash}</button>
                      </div>
                    </div>
                  `).join('')}
                </div>
              ` : ''}
            </div>

            <div>
              <div class="form-group">
                <label class="form-label">页面尺寸与方向</label>
                <select class="form-select" id="img-pagesize">
                  <option value="a4-portrait" ${s.pageSize === 'a4-portrait' ? 'selected' : ''}>标准 A4 纵向（210×297mm）</option>
                  <option value="a4-landscape" ${s.pageSize === 'a4-landscape' ? 'selected' : ''}>标准 A4 横向（297×210mm）</option>
                  <option value="auto" ${s.pageSize === 'auto' ? 'selected' : ''}>自适应每张图片原始比例</option>
                </select>
              </div>
              <div class="form-group">
                <label class="form-label">页边距设置</label>
                <select class="form-select" id="img-margin">
                  <option value="0" ${Number(s.marginMm) === 0 ? 'selected' : ''}>无边距（0 mm）</option>
                  <option value="12" ${Number(s.marginMm) === 12 ? 'selected' : ''}>窄边距（12 mm，推荐）</option>
                  <option value="20" ${Number(s.marginMm) === 20 ? 'selected' : ''}>标准公文边距（20 mm）</option>
                </select>
              </div>
              <div class="form-group">
                <label class="form-label">缩放适配方式</label>
                <select class="form-select" id="img-fit">
                  <option value="contain" ${s.fitMode === 'contain' ? 'selected' : ''}>完整居中显示（不裁剪）</option>
                  <option value="cover" ${s.fitMode === 'cover' ? 'selected' : ''}>铺满页面区域</option>
                </select>
              </div>
              <button class="btn btn-primary btn-lg" style="width:100%" id="btn-execute" data-testid="btn-execute" ${!s.images.length || state.busy ? 'disabled' : ''}>
                ${ICONS.imagePdf} 合成 PDF 文档
              </button>
              ${renderProgress()}
            </div>
          </div>
          ${s.imgResult ? `
            <div class="result-box" style="margin-top:18px" data-testid="result-box">
              <div>
                <div class="result-title">${ICONS.check} 图片转 PDF 完成：${escapeHtml(s.imgResult.filename)}</div>
                <div class="result-meta">共 ${s.imgResult.pageCount} 页 · 文件大小 ${formatBytes(s.imgResult.bytes.byteLength)} · 耗时 ${s.imgResult.elapsedMs} ms</div>
              </div>
              <button class="btn btn-excel" data-download="img2pdf" data-testid="btn-download-result">${ICONS.download} 下载 PDF</button>
            </div>
          ` : ''}
        ` : `
          <div class="grid-2">
            <div>
              <div class="dropzone" data-drop="pdf2png">
                <input type="file" accept=".pdf,application/pdf" data-input="pdf2png" />
                <div class="dropzone-icon">${ICONS.upload}</div>
                <div class="dropzone-title">${s.pdfFile ? escapeHtml(s.pdfFile.name) : '点击或拖入要转图片的 PDF'}</div>
                <div class="dropzone-sub">${s.pdfFile ? `共 ${s.pdfFile.pageCount} 页 · ${formatBytes(s.pdfFile.size)}` : '本地高精度渲染，绝不上传任何文档'}</div>
              </div>
            </div>
            <div>
              <div class="form-group">
                <label class="form-label">导出清晰度（DPI 倍率）</label>
                <select class="form-select" id="png-scale">
                  <option value="1.5" ${Number(s.pngScale) === 1.5 ? 'selected' : ''}>1.5x 标准清晰（适合微信发送）</option>
                  <option value="2" ${Number(s.pngScale) === 2 ? 'selected' : ''}>2.0x 高清推荐（144 DPI）</option>
                  <option value="3" ${Number(s.pngScale) === 3 ? 'selected' : ''}>3.0x 超清印刷级（216 DPI）</option>
                </select>
              </div>
              <div class="form-group">
                <label class="form-label">转换页码范围（留空则转换全部页面）</label>
                <input class="form-input" id="png-range" value="${escapeHtml(s.pngRange)}" placeholder="例如：1-3, 5（留空表示全部）" />
              </div>
              <button class="btn btn-primary btn-lg" style="width:100%" id="btn-execute" data-testid="btn-execute" ${!s.pdfFile || state.busy ? 'disabled' : ''}>
                ${ICONS.imagePdf} 导出高清 PNG 图片
              </button>
              ${renderProgress()}
            </div>
          </div>

          ${s.pngResult ? `
            <div style="margin-top:18px" data-testid="result-box">
              <div class="result-box">
                <div>
                  <div class="result-title">${ICONS.check} 已渲染 ${s.pngResult.images.length} 张高清 PNG</div>
                  <div class="result-meta">本地渲染耗时 ${s.pngResult.elapsedMs} ms</div>
                </div>
                <button class="btn btn-excel" data-download-png-zip="1" data-testid="btn-download-result">${ICONS.download} 打包全部 PNG 为 ZIP</button>
              </div>
              <div class="thumb-grid">
                ${s.pngResult.images.map((im, i) => `
                  <div class="thumb-card">
                    <img src="${im.dataUrl}" alt="${escapeHtml(im.name)}" />
                    <div class="thumb-footer">
                      <span>第 ${im.pageNumber} 页</span>
                      <button class="btn btn-sm btn-secondary" data-download-png="${i}">下载</button>
                    </div>
                  </div>
                `).join('')}
              </div>
            </div>
          ` : ''}
        `}
      </div>
    `;
  }

  function renderPdfOptimize() {
    const s = state.pdfOptimize;
    const firstMeta = s.files[0]?.metadata;
    const metaLabels = [
      ['title', '标题 (Title)'],
      ['author', '作者 (Author)'],
      ['subject', '主题 (Subject)'],
      ['creator', '创建软件 (Creator)'],
      ['producer', '生成引擎 (Producer)'],
      ['creationDate', '创建时间'],
    ];

    return `
      <div class="grid-2">
        <div class="card">
          <div class="card-header"><h3 class="card-title">1. 上传需要压缩 / 清理隐私的 PDF</h3></div>
          <div class="dropzone" data-drop="pdf-optimize">
            <input type="file" accept=".pdf,application/pdf" multiple data-input="pdf-optimize" />
            <div class="dropzone-icon">${ICONS.upload}</div>
            <div class="dropzone-title">点击或拖入 PDF（支持批量优化）</div>
            <div class="dropzone-sub">自动读取作者、软件痕迹等隐私元数据，并压缩 PDF 体积</div>
          </div>
          ${renderLimitBar(s.files.length)}

          ${s.files.length ? `
            <div class="file-list">
              ${s.files.map((f, idx) => `
                <div class="file-item">
                  <span class="file-badge pdf">PDF</span>
                  <div class="file-info">
                    <div class="file-name">${escapeHtml(f.name)}</div>
                    <div class="file-meta">${f.pageCount} 页 · 原始大小 ${formatBytes(f.size)}</div>
                  </div>
                  <button class="btn-icon" data-remove="pdf-optimize:${idx}">${ICONS.trash}</button>
                </div>
              `).join('')}
            </div>
          ` : ''}

          ${firstMeta ? `
            <div style="margin-top:16px">
              <div style="font-size:13px;font-weight:700;color:var(--text-main)">检测到的当前文件元数据（发送给外部前建议清除）：</div>
              <div class="meta-grid">
                ${metaLabels.map(([k, label]) => `
                  <div class="meta-item">
                    <div class="meta-key">${label}</div>
                    <div class="meta-val">${escapeHtml(firstMeta[k] || '（空）')}</div>
                  </div>
                `).join('')}
              </div>
            </div>
          ` : ''}
        </div>

        <div class="card">
          <div class="card-header"><h3 class="card-title">2. 压缩与隐私清理策略</h3></div>
          <div class="form-group">
            <label class="form-label">优化模式</label>
            <select class="form-select" id="opt-mode">
              <option value="compress" ${s.mode === 'compress' ? 'selected' : ''}>强力压缩（缩小扫描件与图片型 PDF 体积）</option>
              <option value="lossless" ${s.mode === 'lossless' ? 'selected' : ''}>无损结构优化（保留纯矢量文字，精简冗余对象）</option>
            </select>
          </div>

          ${s.mode === 'compress' ? `
            <div class="form-group">
              <label class="form-label"><span>图像压缩质量</span><span class="form-label-val">${Math.round(s.jpegQuality * 100)}%</span></label>
              <input class="form-range" type="range" id="opt-quality" min="0.3" max="0.85" step="0.05" value="${s.jpegQuality}" />
            </div>
            <div class="form-group">
              <label class="form-label">渲染清晰度倍率</label>
              <select class="form-select" id="opt-scale">
                <option value="1.15" ${Number(s.renderScale) === 1.15 ? 'selected' : ''}>1.15x 极限瘦身（适合发邮件/上传附件）</option>
                <option value="1.4" ${Number(s.renderScale) === 1.4 ? 'selected' : ''}>1.4x 均衡清晰（推荐）</option>
                <option value="1.8" ${Number(s.renderScale) === 1.8 ? 'selected' : ''}>1.8x 高清轻度压缩</option>
              </select>
            </div>
          ` : ''}

          <label class="checkbox-row" style="margin-top:8px">
            <input type="checkbox" id="opt-clean-meta" ${s.cleanMetadata ? 'checked' : ''} />
            <span>彻底抹除全部隐私元数据（作者、软件、主题、创建/修改日期）</span>
          </label>

          <button class="btn btn-primary btn-lg" style="width:100%;margin-top:12px" id="btn-execute" data-testid="btn-execute" ${!s.files.length || state.busy ? 'disabled' : ''}>
            ${ICONS.compress} 执行压缩与隐私清理
          </button>
          ${renderProgress()}
        </div>
      </div>

      ${s.result ? `
        <div class="card" data-testid="result-box">
          <div class="result-box" style="margin-bottom:12px">
            <div>
              <div class="result-title">${ICONS.check} 优化与隐私清理完成</div>
              <div class="result-meta">共处理 ${s.result.files.length} 个文件 · 隐私元数据已全部清空 · 本地耗时 ${s.result.elapsedMs} ms</div>
            </div>
            ${s.result.files.length === 1
              ? `<button class="btn btn-excel" data-download-opt="0" data-testid="btn-download-result">${ICONS.download} 下载优化后 PDF</button>`
              : `<button class="btn btn-excel" data-download-opt-zip="1" data-testid="btn-download-result">${ICONS.download} 打包全部为 ZIP</button>`}
          </div>
          <div class="file-list">
            ${s.result.files.map((f, i) => `
              <div class="file-item">
                <span class="file-badge pdf">PDF</span>
                <div class="file-info">
                  <div class="file-name">${escapeHtml(f.name)}</div>
                  <div class="file-meta">原始 ${formatBytes(f.originalSize)} → 优化后 <strong>${formatBytes(f.newSize)}</strong>（${f.savedPercent >= 0 ? `减少 ${f.savedPercent}%` : '已重构清理'}）· 作者/软件元数据已清空</div>
                </div>
                <button class="btn btn-sm btn-secondary" data-download-opt="${i}">${ICONS.download} 下载</button>
              </div>
            `).join('')}
          </div>
        </div>
      ` : ''}
    `;
  }

  function renderExcelMerge() {
    const s = state.excelMerge;
    return `
      <div class="grid-2">
        <div class="card">
          <div class="card-header"><h3 class="card-title">1. 上传多个 Excel / CSV 工作簿</h3></div>
          <div class="dropzone excel-zone" data-drop="excel-merge">
            <input type="file" accept=".xlsx,.xls,.csv" multiple data-input="excel-merge" />
            <div class="dropzone-icon">${ICONS.upload}</div>
            <div class="dropzone-title">点击或拖入多个 .xlsx / .xls / .csv 文件</div>
            <div class="dropzone-sub">自动识别中文编码（UTF-8 / GBK），自动对齐不同列序与空格差异的表头</div>
          </div>
          ${renderLimitBar(s.files.length)}

          ${s.files.length ? `
            <div class="file-list">
              ${s.files.map((f, idx) => `
                <div class="file-item">
                  <span class="file-badge excel">XLSX</span>
                  <div class="file-info">
                    <div class="file-name">${escapeHtml(f.filename)}</div>
                    <div class="file-meta">${f.sheets.length} 个工作表 · 共 ${f.totalRows} 行数据 · ${formatBytes(f.size)}</div>
                  </div>
                  <button class="btn-icon" data-remove="excel-merge:${idx}">${ICONS.trash}</button>
                </div>
              `).join('')}
            </div>
          ` : ''}
        </div>

        <div class="card">
          <div class="card-header"><h3 class="card-title">2. 智能合并选项</h3></div>
          <label class="checkbox-row">
            <input type="checkbox" id="em-all-sheets" ${s.includeAllSheets ? 'checked' : ''} />
            <span>合并每个工作簿中的<strong>全部非空工作表 (Sheet)</strong></span>
          </label>
          <label class="checkbox-row">
            <input type="checkbox" id="em-source-file" ${s.addSourceFileCol ? 'checked' : ''} />
            <span>自动新增「<strong>来源文件名</strong>」列（方便溯源）</span>
          </label>
          <label class="checkbox-row">
            <input type="checkbox" id="em-source-sheet" ${s.addSourceSheetCol ? 'checked' : ''} />
            <span>自动新增「<strong>来源工作表</strong>」列</span>
          </label>
          <label class="checkbox-row">
            <input type="checkbox" id="em-norm-headers" ${s.normalizeHeadersOpt ? 'checked' : ''} />
            <span>智能表头归一化（自动消除首尾空格、全半角括号差异）</span>
          </label>
          <label class="checkbox-row">
            <input type="checkbox" id="em-dedup" ${s.deduplicateRows ? 'checked' : ''} />
            <span>自动去除完全重复的数据行</span>
          </label>

          <button class="btn btn-excel btn-lg" style="width:100%;margin-top:14px" id="btn-execute" data-testid="btn-execute" ${!s.files.length || state.busy ? 'disabled' : ''}>
            ${ICONS.excelMerge} 一键智能合并为汇总 .xlsx
          </button>
          ${renderProgress()}
        </div>
      </div>

      ${s.result ? `
        <div class="card" data-testid="result-box">
          <div class="result-box" style="margin-bottom:16px">
            <div>
              <div class="result-title">${ICONS.check} 多表合并完成：共 ${s.result.totalRows} 行数据</div>
              <div class="result-meta">来源 ${s.result.sourceCount} 个文件 / ${s.result.totalSheets} 个工作表 · 自动归一化为 ${s.result.headers.length} 列 · 耗时 ${s.result.elapsedMs} ms</div>
            </div>
            <button class="btn btn-excel" data-download="excel-merge" data-testid="btn-download-result">${ICONS.download} 下载格式化汇总 .xlsx</button>
          </div>
          <div class="table-wrap">
            <table class="data-table">
              <thead><tr>${s.result.headers.map((h) => `<th>${escapeHtml(h)}</th>`).join('')}</tr></thead>
              <tbody>
                ${s.result.previewRows.slice(0, 20).map((row) => `
                  <tr>${s.result.headers.map((h) => `<td>${escapeHtml(row[h] ?? '')}</td>`).join('')}</tr>
                `).join('')}
              </tbody>
            </table>
          </div>
          ${s.result.totalRows > 20 ? `<div style="font-size:12px;color:var(--text-muted);margin-top:8px">上方预览前 20 行，下载的 .xlsx 包含全部 ${s.result.totalRows} 行数据及「合并来源统计」工作表。</div>` : ''}
        </div>
      ` : ''}
    `;
  }

  function renderExcelSplit() {
    const s = state.excelSplit;
    const sheet = s.file?.sheets?.[s.sheetIdx];
    const previewGroups = sheet && s.columnName ? analyzeSplitGroups(sheet, s.columnName) : [];
    const pro = isProUnlocked();

    return `
      <div class="grid-2">
        <div class="card">
          <div class="card-header"><h3 class="card-title">1. 上传总表（Excel / CSV）</h3></div>
          <div class="dropzone excel-zone" data-drop="excel-split">
            <input type="file" accept=".xlsx,.xls,.csv" data-input="excel-split" />
            <div class="dropzone-icon">${ICONS.upload}</div>
            <div class="dropzone-title">${s.file ? escapeHtml(s.file.filename) : '点击或拖入需要按列拆分的表格'}</div>
            <div class="dropzone-sub">${s.file ? `${s.file.sheets.length} 个工作表 · 共 ${s.file.totalRows} 行数据` : '例如：把全国销售总表按「部门 / 区域 / 销售员」拆给各负责人'}</div>
          </div>

          ${previewGroups.length ? `
            <div style="margin-top:16px">
              <div style="font-size:13px;font-weight:700;color:var(--text-main)">实时分组预览：共将拆分为 <span style="color:var(--excel-accent)">${previewGroups.length}</span> 个独立 .xlsx 工作簿</div>
              <div class="chip-list">
                ${previewGroups.map((g) => `<span class="group-chip">${escapeHtml(g.key)} <span class="cnt">${g.count} 行</span></span>`).join('')}
              </div>
            </div>
          ` : ''}
        </div>

        <div class="card">
          <div class="card-header"><h3 class="card-title">2. 拆分列与输出格式</h3></div>
          ${s.file ? `
            <div class="form-group">
              <label class="form-label">选择工作表 (Sheet)</label>
              <select class="form-select" id="es-sheet">
                ${s.file.sheets.map((sh, i) => `<option value="${i}" ${i === s.sheetIdx ? 'selected' : ''}>${escapeHtml(sh.name)}（${sh.rows.length} 行）</option>`).join('')}
              </select>
            </div>
            <div class="form-group">
              <label class="form-label">按哪一列进行拆分？（如 部门 / 区域 / 销售员）</label>
              <select class="form-select" id="es-col">
                ${(sheet?.headers || []).map((h) => `<option value="${escapeHtml(h)}" ${h === s.columnName ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
              </select>
            </div>
          ` : `<div style="font-size:13px;color:var(--text-muted);margin-bottom:14px">上传表格或点击右上角「一键加载示例文件体验」后，即可选择拆分依据列。</div>`}

          <div class="form-group">
            <label class="form-label">导出文件命名格式</label>
            <select class="form-select" id="es-pattern">
              <option value="prefix" ${s.namePattern === 'prefix' ? 'selected' : ''}>原文件名_分组值.xlsx（推荐）</option>
              <option value="groupOnly" ${s.namePattern === 'groupOnly' ? 'selected' : ''}>仅分组值.xlsx（如 华东大区.xlsx）</option>
            </select>
          </div>
          <label class="checkbox-row">
            <input type="checkbox" id="es-sum-row" ${s.addSummaryRow ? 'checked' : ''} />
            <span>在每个拆分表底部自动追加<strong>数值列合计行</strong>与美化表头</span>
          </label>

          <button class="btn btn-excel btn-lg" style="width:100%;margin-top:12px" id="btn-execute" data-testid="btn-execute" ${!sheet || !s.columnName || state.busy ? 'disabled' : ''}>
            ${ICONS.excelSplit} 一键拆分为多个格式化 .xlsx
          </button>
          ${renderProgress()}
        </div>
      </div>

      ${s.result ? `
        <div class="card" data-testid="result-box">
          <div class="result-box" style="margin-bottom:14px">
            <div>
              <div class="result-title">${ICONS.check} 按列拆分完成：生成 ${s.result.totalGroups} 个独立工作簿</div>
              <div class="result-meta">共覆盖 ${s.result.totalRows} 行数据 · 已自动设置表头样式、冻结首行与中文列宽 · 耗时 ${s.result.elapsedMs} ms</div>
            </div>
            <button class="btn btn-excel" data-download-es-zip="1" data-testid="btn-download-result">
              ${ICONS.download} ${!pro && s.result.files.length > FREE_BATCH_LIMIT ? `打包全部 ${s.result.files.length} 表为 ZIP (专业版)` : `打包全部 ${s.result.files.length} 个表为 ZIP`}
            </button>
          </div>
          <div class="file-list">
            ${s.result.files.map((f, i) => `
              <div class="file-item">
                <span class="file-badge excel">XLSX</span>
                <div class="file-info">
                  <div class="file-name">${escapeHtml(f.name)}</div>
                  <div class="file-meta">分组「${escapeHtml(f.groupKey)}」 · ${f.rowCount} 行数据 · ${formatBytes(f.bytes.byteLength)}</div>
                </div>
                <button class="btn btn-sm btn-secondary" data-download-es="${i}">${ICONS.download} 单独下载</button>
              </div>
            `).join('')}
          </div>
        </div>
      ` : ''}
    `;
  }

  function renderExcelReconcile() {
    const s = state.excelReconcile;
    const sheetA = s.fileA?.sheets?.[s.sheetIdxA];
    const sheetB = s.fileB?.sheets?.[s.sheetIdxB];
    const commonNonKey = sheetA && sheetB
      ? sheetA.headers.filter((h) => h !== s.keyColumnA && sheetB.headers.includes(h))
      : [];

    const filteredRecords = s.result
      ? s.result.records.filter((r) => s.filterStatus === 'all' || r.statusCode === s.filterStatus)
      : [];

    return `
      <div class="grid-2-equal">
        <div class="card">
          <div class="card-header"><h3 class="card-title">${state.lang === 'en' ? 'Table A (Baseline — e.g. ERP / Orders)' : '表 A（基准表 · 如系统订单/财务台账）'}</h3></div>
          <div class="dropzone excel-zone compact" data-drop="rec-a">
            <input type="file" accept=".xlsx,.xls,.csv" data-input="rec-a" />
            <div class="dropzone-icon">${ICONS.upload}</div>
            <div class="dropzone-title">${s.fileA ? escapeHtml(s.fileA.filename) : escapeHtml(t().dropRecA)}</div>
            <div class="dropzone-sub">${s.fileA ? `${s.fileA.sheets.length} sheets · ${s.fileA.totalRows} rows` : '.xlsx / .xls / .csv'}</div>
          </div>
          ${sheetA ? `
            <div class="form-row" style="margin-top:12px">
              <div class="form-group" style="margin:0">
                <label class="form-label">表 A 工作表</label>
                <select class="form-select" id="rec-sheet-a">
                  ${s.fileA.sheets.map((sh, i) => `<option value="${i}" ${i === s.sheetIdxA ? 'selected' : ''}>${escapeHtml(sh.name)}</option>`).join('')}
                </select>
              </div>
              <div class="form-group" style="margin:0">
                <label class="form-label">表 A 对账主键列</label>
                <select class="form-select" id="rec-key-a">
                  ${sheetA.headers.map((h) => `<option value="${escapeHtml(h)}" ${h === s.keyColumnA ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
                </select>
              </div>
            </div>
          ` : ''}
        </div>

        <div class="card">
          <div class="card-header"><h3 class="card-title">${state.lang === 'en' ? 'Table B (Counterpart — e.g. Bank Statement)' : '表 B（核对表 · 如银行流水/供应商账单）'}</h3></div>
          <div class="dropzone excel-zone compact" data-drop="rec-b">
            <input type="file" accept=".xlsx,.xls,.csv" data-input="rec-b" />
            <div class="dropzone-icon">${ICONS.upload}</div>
            <div class="dropzone-title">${s.fileB ? escapeHtml(s.fileB.filename) : escapeHtml(t().dropRecB)}</div>
            <div class="dropzone-sub">${s.fileB ? `${s.fileB.sheets.length} sheets · ${s.fileB.totalRows} rows` : '.xlsx / .xls / .csv'}</div>
          </div>
          ${sheetB ? `
            <div class="form-row" style="margin-top:12px">
              <div class="form-group" style="margin:0">
                <label class="form-label">表 B 工作表</label>
                <select class="form-select" id="rec-sheet-b">
                  ${s.fileB.sheets.map((sh, i) => `<option value="${i}" ${i === s.sheetIdxB ? 'selected' : ''}>${escapeHtml(sh.name)}</option>`).join('')}
                </select>
              </div>
              <div class="form-group" style="margin:0">
                <label class="form-label">表 B 对账主键列</label>
                <select class="form-select" id="rec-key-b">
                  ${sheetB.headers.map((h) => `<option value="${escapeHtml(h)}" ${h === s.keyColumnB ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
                </select>
              </div>
            </div>
          ` : ''}
        </div>
      </div>

      <div class="card">
        <div class="card-header"><h3 class="card-title">对账规则与比对字段</h3></div>
        ${commonNonKey.length ? `
          <div class="form-group">
            <label class="form-label">勾选需要逐行比对数值/内容的共同列（系统已自动识别）：</label>
            <div class="col-picker">
              ${commonNonKey.map((c) => {
                const checked = s.selectedCompareCols.includes(c);
                return `<label class="col-pill ${checked ? 'checked' : ''}"><input type="checkbox" data-rec-col="${escapeHtml(c)}" ${checked ? 'checked' : ''} />${escapeHtml(c)}</label>`;
              }).join('')}
            </div>
          </div>
        ` : `<div style="font-size:13px;color:var(--text-muted);margin-bottom:12px">上传表 A 和表 B 后将自动匹配共同列进行数值与内容核对。</div>`}

        <div class="form-row" style="align-items:center">
          <label class="checkbox-row" style="margin:0">
            <input type="checkbox" id="rec-ignore-space" ${s.ignoreCaseAndSpaces ? 'checked' : ''} />
            <span>主键与文本对比忽略首尾空格及字母大小写</span>
          </label>
          <div style="display:flex;align-items:center;gap:8px;justify-content:flex-end">
            <label style="font-size:13px;font-weight:600;white-space:nowrap">数值误差容差：</label>
            <input class="form-input" style="width:110px" type="number" step="0.01" min="0" id="rec-tol" value="${s.numericTolerance}" />
          </div>
        </div>

        <div style="margin-top:16px;display:flex;justify-content:flex-end">
          <button class="btn btn-excel btn-lg" id="btn-execute" data-testid="btn-execute" ${!sheetA || !sheetB || state.busy ? 'disabled' : ''}>
            ${ICONS.reconcile} ${escapeHtml(t().execExcelRec)}
          </button>
        </div>
        ${renderProgress()}
      </div>

      ${s.result ? `
        <div class="card" data-testid="result-box">
          <div class="result-box" style="margin-bottom:16px">
            <div>
              <div class="result-title">${ICONS.check} 两表对账完成（共核对 ${s.result.summary.totalUniqueKeys} 个唯一主键）</div>
              <div class="result-meta">
                耗时 ${s.result.elapsedMs} ms · ${s.result.dupRecords.length ? `⚠ 发现 ${s.result.dupRecords.length} 组表内重复主键（已单独记录于报表 Sheet 4）` : '两表均无表内重复主键'}
              </div>
            </div>
            <button class="btn btn-excel" data-download="excel-reconcile" data-testid="btn-download-result">${ICONS.download} 下载四色标注对账 .xlsx</button>
          </div>

          <div class="kpi-grid">
            <div class="kpi-card green"><div class="kpi-label">${escapeHtml(t().kpiMatch)}</div><div class="kpi-val" data-testid="kpi-match">${s.result.summary.match}</div></div>
            <div class="kpi-card amber"><div class="kpi-label">${escapeHtml(t().kpiDiff)}</div><div class="kpi-val" data-testid="kpi-diff">${s.result.summary.diff}</div></div>
            <div class="kpi-card blue"><div class="kpi-label">${escapeHtml(t().kpiOnlyA)}</div><div class="kpi-val" data-testid="kpi-only-a">${s.result.summary.onlyA}</div></div>
            <div class="kpi-card red"><div class="kpi-label">${escapeHtml(t().kpiOnlyB)}</div><div class="kpi-val" data-testid="kpi-only-b">${s.result.summary.onlyB}</div></div>
            <div class="kpi-card"><div class="kpi-label">${escapeHtml(t().kpiDups)}</div><div class="kpi-val" data-testid="kpi-dups">${s.result.dupRecords.length}</div></div>
          </div>

          <div class="seg-tabs">
            <button class="seg-tab ${s.filterStatus === 'all' ? 'active' : ''}" data-rec-filter="all">全部 (${s.result.records.length})</button>
            <button class="seg-tab ${s.filterStatus === 'diff' ? 'active' : ''}" data-rec-filter="diff">数值有差异 (${s.result.summary.diff})</button>
            <button class="seg-tab ${s.filterStatus === 'only-a' ? 'active' : ''}" data-rec-filter="only-a">仅表A有 (${s.result.summary.onlyA})</button>
            <button class="seg-tab ${s.filterStatus === 'only-b' ? 'active' : ''}" data-rec-filter="only-b">仅表B有 (${s.result.summary.onlyB})</button>
            <button class="seg-tab ${s.filterStatus === 'match' ? 'active' : ''}" data-rec-filter="match">完全一致 (${s.result.summary.match})</button>
          </div>

          <div class="table-wrap">
            <table class="data-table">
              <thead>
                <tr>
                  <th>对账状态</th>
                  <th>主键 (${escapeHtml(s.result.summary.keyLabel)})</th>
                  <th>差异说明</th>
                  ${s.result.compareColumns.map((c) => `<th>${escapeHtml(c.label)}(表A)</th><th>${escapeHtml(c.label)}(表B)</th>`).join('')}
                </tr>
              </thead>
              <tbody>
                ${filteredRecords.slice(0, 60).map((r) => `
                  <tr class="row-${r.statusCode}">
                    <td><span class="status-pill ${r.statusCode}">${escapeHtml(r.status)}</span></td>
                    <td style="font-family:var(--font-mono);font-weight:600">${escapeHtml(r.key)}</td>
                    <td>${escapeHtml(r.note)}</td>
                    ${r.cols.map((cd) => `
                      <td class="${cd.changed ? 'diff-cell' : ''}">${escapeHtml(cd.valA)}</td>
                      <td class="${cd.changed ? 'diff-cell' : ''}">${escapeHtml(cd.valB)}</td>
                    `).join('')}
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>
      ` : ''}
    `;
  }

  function renderProModal() {
    if (!state.proModalOpen) return '';
    const lic = getLicenseState();
    const tr = t();
    const storeUrl = getStoreUrl();
    return `
      <div class="modal-backdrop" id="pro-modal-backdrop" data-testid="pro-modal">
        <div class="modal-card">
          <div class="modal-header">
            <div>
              <h2>${escapeHtml(tr.modalTitle)}</h2>
              <p>${escapeHtml(tr.modalSub)}</p>
            </div>
            <button class="modal-close" id="btn-close-pro-modal" data-testid="btn-close-pro-modal">${ICONS.close}</button>
          </div>
          <div class="modal-body">
            ${state.proModalReason ? `
              <div style="background:#FFFBEB;border:1px solid #FDE68A;color:#92400E;padding:10px 12px;border-radius:10px;font-size:13px;margin-bottom:14px">
                ${escapeHtml(state.proModalReason)}
              </div>
            ` : ''}

            <ul class="pro-feature-list">
              <li>${ICONS.check}<span>${tr.modalFeat1}</span></li>
              <li>${ICONS.check}<span>${tr.modalFeat2}</span></li>
              <li>${ICONS.check}<span>${tr.modalFeat3}</span></li>
              <li>${ICONS.check}<span>${tr.modalFeat4}</span></li>
            </ul>

            <div style="display:flex;gap:10px;margin-bottom:18px;flex-wrap:wrap">
              <a class="btn btn-primary" style="flex:1" href="${escapeHtml(storeUrl)}" target="_blank" rel="noopener noreferrer" data-testid="modal-store-link">
                ${ICONS.crown} ${escapeHtml(tr.modalCta)}
              </a>
            </div>

            <div style="border-top:1px solid var(--border);padding-top:16px">
              <label class="form-label form-label-inline">${ICONS.key} <span>${escapeHtml(tr.modalKeyLabel)}</span></label>
              <div class="license-input-row">
                <input class="form-input" id="input-license-key" data-testid="input-license-key" value="${escapeHtml(state.licenseInput)}" placeholder="${escapeHtml(tr.modalKeyPlaceholder)}" />
                <button class="btn btn-excel" id="btn-activate-license" data-testid="btn-activate-license">${escapeHtml(tr.modalActivate)}</button>
              </div>
              ${state.licenseFeedback ? `
                <div class="license-msg ${state.licenseFeedback.valid ? 'ok' : 'err'}" data-testid="license-feedback">
                  ${escapeHtml(state.licenseFeedback.message)}
                </div>
              ` : ''}
              ${lic.isPro && !lic.builtInPro ? `
                <div style="margin-top:12px;display:flex;justify-content:space-between;align-items:center;font-size:12.5px;color:#065F46;background:#ECFDF5;padding:8px 12px;border-radius:8px">
                  <span>${escapeHtml(tr.modalActivePrefix)}${escapeHtml(lic.productName)} (#${escapeHtml(lic.keyId)})</span>
                  <button class="btn btn-sm btn-danger-ghost" id="btn-deactivate-license" data-testid="btn-deactivate-license">${escapeHtml(tr.modalDeactivate)}</button>
                </div>
              ` : ''}
            </div>
          </div>
        </div>
      </div>
    `;
  }

  function renderActiveWorkspace() {
    switch (state.activeTool) {
      case 'pdf-merge': return renderPdfMerge();
      case 'pdf-split': return renderPdfSplit();
      case 'pdf-watermark': return renderPdfWatermark();
      case 'pdf-images': return renderPdfImages();
      case 'pdf-optimize': return renderPdfOptimize();
      case 'excel-merge': return renderExcelMerge();
      case 'excel-split': return renderExcelSplit();
      case 'excel-reconcile': return renderExcelReconcile();
      default: return renderPdfMerge();
    }
  }

  function render() {
    const tool = TOOLS.find((it) => it.id === state.activeTool) || TOOLS[0];
    const tr = t();
    const tm = tr.tools[tool.id] || tool;
    document.title = tr.docTitle;
    document.documentElement.lang = state.lang === 'en' ? 'en' : 'zh-CN';

    rootEl.innerHTML = `
      <div class="app-shell">
        ${renderSidebar()}
        <main class="main-area">
          <header class="topbar">
            <div class="topbar-left">
              <h1>
                ${escapeHtml(tm.title)}
                <span class="tool-category-tag ${tool.group}">${tool.group === 'pdf' ? escapeHtml(tr.catPdf) : escapeHtml(tr.catExcel)}</span>
              </h1>
              <p class="topbar-sub">${escapeHtml(tm.subtitle)}</p>
            </div>
            <div class="topbar-right">
              <div class="lang-toggle" data-testid="lang-toggle" role="group" aria-label="Language">
                <button class="lang-btn ${state.lang === 'zh' ? 'active' : ''}" data-set-lang="zh" data-testid="btn-lang-zh">中文</button>
                <button class="lang-btn ${state.lang === 'en' ? 'active' : ''}" data-set-lang="en" data-testid="btn-lang-en">EN</button>
              </div>
              <button class="btn btn-demo ${tool.group === 'excel' ? 'excel' : ''}" id="btn-load-demo" data-testid="btn-load-demo" ${state.busy ? 'disabled' : ''}>
                ${ICONS.sparkle} ${escapeHtml(tr.btnDemo)}
              </button>
              <span class="privacy-badge">${ICONS.shield} ${escapeHtml(tr.privacyBadge)}</span>
            </div>
          </header>
          <section class="workspace-content">
            ${renderActiveWorkspace()}
          </section>
        </main>
      </div>
      ${renderProModal()}
    `;

    bindEvents();

    // Update live watermark preview canvas if active
    if (state.activeTool === 'pdf-watermark') {
      const wmCanvas = rootEl.querySelector('#wm-preview-canvas');
      if (wmCanvas) renderWatermarkPreview(wmCanvas, state.pdfWatermark);
    }
  }

  // ---- File Intake ----
  async function handleFilesAdded(dropType, fileList) {
    const items = await readFilesAsBytes(fileList);
    if (!items.length) return;

    try {
      if (dropType === 'pdf-merge') {
        if (!enforceBatchOrPrompt(state.pdfMerge.files, items.length)) return;
        for (const it of items) {
          const info = await inspectPdf(it.bytes);
          state.pdfMerge.files.push({
            id: crypto.randomUUID ? crypto.randomUUID() : String(Math.random()),
            name: it.name,
            bytes: it.bytes,
            size: it.size,
            pageCount: info.pageCount,
            pageRange: '',
          });
        }
        state.pdfMerge.result = null;
      } else if (dropType === 'pdf-split') {
        const it = items[0];
        const info = await inspectPdf(it.bytes);
        state.pdfSplit.file = { name: it.name, bytes: it.bytes, size: it.size, pageCount: info.pageCount };
        state.pdfSplit.result = null;
      } else if (dropType === 'pdf-watermark') {
        if (!enforceBatchOrPrompt(state.pdfWatermark.files, items.length)) return;
        for (const it of items) {
          const info = await inspectPdf(it.bytes);
          state.pdfWatermark.files.push({ name: it.name, bytes: it.bytes, size: it.size, pageCount: info.pageCount });
        }
        state.pdfWatermark.result = null;
      } else if (dropType === 'img2pdf') {
        if (!enforceBatchOrPrompt(state.pdfImages.images, items.length)) return;
        for (const it of items) {
          state.pdfImages.images.push({
            id: crypto.randomUUID ? crypto.randomUUID() : String(Math.random()),
            name: it.name,
            bytes: it.bytes,
            size: it.size,
          });
        }
        state.pdfImages.imgResult = null;
      } else if (dropType === 'pdf2png') {
        const it = items[0];
        const info = await inspectPdf(it.bytes);
        state.pdfImages.pdfFile = { name: it.name, bytes: it.bytes, size: it.size, pageCount: info.pageCount };
        state.pdfImages.pngResult = null;
      } else if (dropType === 'pdf-optimize') {
        if (!enforceBatchOrPrompt(state.pdfOptimize.files, items.length)) return;
        for (const it of items) {
          const info = await inspectPdf(it.bytes);
          state.pdfOptimize.files.push({
            name: it.name,
            bytes: it.bytes,
            size: it.size,
            pageCount: info.pageCount,
            metadata: info.metadata,
          });
        }
        state.pdfOptimize.result = null;
      } else if (dropType === 'excel-merge') {
        if (!enforceBatchOrPrompt(state.excelMerge.files, items.length)) return;
        for (const it of items) {
          const parsed = readSpreadsheet(it.bytes, it.name);
          state.excelMerge.files.push({ ...parsed, size: it.size });
        }
        state.excelMerge.result = null;
      } else if (dropType === 'excel-split') {
        const it = items[0];
        const parsed = readSpreadsheet(it.bytes, it.name);
        if (!parsed.sheets.length) throw new Error('该表格中未找到有效数据工作表');
        state.excelSplit.file = { ...parsed, size: it.size };
        state.excelSplit.sheetIdx = 0;
        state.excelSplit.columnName = parsed.sheets[0].headers[0] || '';
        state.excelSplit.result = null;
      } else if (dropType === 'rec-a') {
        const it = items[0];
        const parsed = readSpreadsheet(it.bytes, it.name);
        if (!parsed.sheets.length) throw new Error('表 A 中未找到有效数据工作表');
        state.excelReconcile.fileA = { ...parsed, size: it.size };
        state.excelReconcile.sheetIdxA = 0;
        autoMatchReconcileColumns();
        state.excelReconcile.result = null;
      } else if (dropType === 'rec-b') {
        const it = items[0];
        const parsed = readSpreadsheet(it.bytes, it.name);
        if (!parsed.sheets.length) throw new Error('表 B 中未找到有效数据工作表');
        state.excelReconcile.fileB = { ...parsed, size: it.size };
        state.excelReconcile.sheetIdxB = 0;
        autoMatchReconcileColumns();
        state.excelReconcile.result = null;
      }
      render();
    } catch (err) {
      showToast(`读取文件失败: ${err.message}`, 'error');
    }
  }

  function bindEvents() {
    // Language switcher (ZH / EN)
    rootEl.querySelectorAll('[data-set-lang]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const nextLang = btn.getAttribute('data-set-lang');
        if (nextLang === 'en' || nextLang === 'zh') {
          state.lang = nextLang;
          saveLang(nextLang);
          render();
        }
      });
    });

    // Sidebar nav
    rootEl.querySelectorAll('[data-tool]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.activeTool = btn.getAttribute('data-tool');
        render();
      });
    });

    // Demo loader & Execute
    rootEl.querySelector('#btn-load-demo')?.addEventListener('click', loadDemoForActiveTool);
    rootEl.querySelector('#btn-execute')?.addEventListener('click', executeActiveTool);

    // Pro modal controls
    rootEl.querySelector('#btn-open-pro-modal')?.addEventListener('click', () => openProModal());
    rootEl.querySelectorAll('[data-action="open-pro"]').forEach((el) =>
      el.addEventListener('click', () => openProModal())
    );
    rootEl.querySelector('#btn-close-pro-modal')?.addEventListener('click', closeProModal);
    rootEl.querySelector('#pro-modal-backdrop')?.addEventListener('click', (e) => {
      if (e.target.id === 'pro-modal-backdrop') closeProModal();
    });
    rootEl.querySelector('#input-license-key')?.addEventListener('input', (e) => {
      state.licenseInput = e.target.value;
    });
    rootEl.querySelector('#btn-activate-license')?.addEventListener('click', () => {
      const res = activateLicense(state.licenseInput);
      state.licenseFeedback = res;
      if (res.valid) {
        showToast('专业版激活成功！已解锁全部无限制功能', 'success');
      }
      render();
    });
    rootEl.querySelector('#btn-deactivate-license')?.addEventListener('click', () => {
      deactivateLicense();
      state.licenseInput = '';
      state.licenseFeedback = { valid: false, message: '已退出激活，恢复为免费体验版' };
      showToast('已恢复为免费体验版', 'info');
      render();
    });

    // Dropzones
    rootEl.querySelectorAll('[data-drop]').forEach((zone) => {
      const dropType = zone.getAttribute('data-drop');
      const input = zone.querySelector('input[type="file"]');
      zone.addEventListener('click', (e) => {
        if (e.target.tagName !== 'INPUT') input?.click();
      });
      input?.addEventListener('change', (e) => {
        // Snapshot FileList BEFORE resetting value so async readers never lose files #2..#N
        const pickedFiles = Array.from(e.target.files || []);
        e.target.value = '';
        if (pickedFiles.length) handleFilesAdded(dropType, pickedFiles);
      });
      zone.addEventListener('dragover', (e) => {
        e.preventDefault();
        zone.classList.add('dragover');
      });
      zone.addEventListener('dragleave', () => zone.classList.remove('dragover'));
      zone.addEventListener('drop', (e) => {
        e.preventDefault();
        zone.classList.remove('dragover');
        const droppedFiles = Array.from(e.dataTransfer?.files || []);
        if (droppedFiles.length) handleFilesAdded(dropType, droppedFiles);
      });
    });

    // Drag reorder lists
    rootEl.querySelectorAll('[data-drag-idx]').forEach((item) => {
      const idx = Number(item.getAttribute('data-drag-idx'));
      const listKey = item.getAttribute('data-drag-list');
      item.addEventListener('dragstart', () => {
        dragSrcIndex = idx;
        item.classList.add('dragging');
      });
      item.addEventListener('dragend', () => item.classList.remove('dragging'));
      item.addEventListener('dragover', (e) => e.preventDefault());
      item.addEventListener('drop', (e) => {
        e.preventDefault();
        if (dragSrcIndex === null || dragSrcIndex === idx) return;
        const arr = listKey === 'pdf-merge' ? state.pdfMerge.files : state.pdfImages.images;
        const [moved] = arr.splice(dragSrcIndex, 1);
        arr.splice(idx, 0, moved);
        dragSrcIndex = null;
        render();
      });
    });

    // Move up/down, remove, clear
    rootEl.querySelectorAll('[data-move]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const [listKey, idxStr, dirStr] = btn.getAttribute('data-move').split(':');
        const idx = Number(idxStr);
        const dir = Number(dirStr);
        const arr = listKey === 'pdf-merge' ? state.pdfMerge.files : state.pdfImages.images;
        const target = idx + dir;
        if (target < 0 || target >= arr.length) return;
        [arr[idx], arr[target]] = [arr[target], arr[idx]];
        render();
      });
    });

    rootEl.querySelectorAll('[data-remove]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const [listKey, idxStr] = btn.getAttribute('data-remove').split(':');
        const idx = Number(idxStr);
        if (listKey === 'pdf-merge') state.pdfMerge.files.splice(idx, 1);
        else if (listKey === 'pdf-watermark') state.pdfWatermark.files.splice(idx, 1);
        else if (listKey === 'img2pdf') state.pdfImages.images.splice(idx, 1);
        else if (listKey === 'pdf-optimize') state.pdfOptimize.files.splice(idx, 1);
        else if (listKey === 'excel-merge') state.excelMerge.files.splice(idx, 1);
        render();
      });
    });

    rootEl.querySelectorAll('[data-clear]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const k = btn.getAttribute('data-clear');
        if (k === 'pdf-merge') { state.pdfMerge.files = []; state.pdfMerge.result = null; }
        render();
      });
    });

    // PDF Merge page range inputs
    rootEl.querySelectorAll('[data-merge-range]').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const idx = Number(inp.getAttribute('data-merge-range'));
        if (state.pdfMerge.files[idx]) state.pdfMerge.files[idx].pageRange = e.target.value;
      });
    });

    // PDF Split controls
    rootEl.querySelectorAll('[data-split-mode]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.pdfSplit.mode = btn.getAttribute('data-split-mode');
        render();
      });
    });
    rootEl.querySelector('#split-range-input')?.addEventListener('input', (e) => {
      state.pdfSplit.rangeText = e.target.value;
    });
    rootEl.querySelector('#split-everyn-input')?.addEventListener('input', (e) => {
      state.pdfSplit.everyN = Math.max(1, Number.parseInt(e.target.value, 10) || 1);
      render();
    });

    // PDF Watermark controls (live preview without full re-render flicker!)
    const updateWmPreview = () => {
      const canvas = rootEl.querySelector('#wm-preview-canvas');
      if (canvas) renderWatermarkPreview(canvas, state.pdfWatermark);
    };
    rootEl.querySelector('#wm-text')?.addEventListener('input', (e) => {
      state.pdfWatermark.text = e.target.value;
      updateWmPreview();
    });
    rootEl.querySelector('#wm-opacity')?.addEventListener('input', (e) => {
      state.pdfWatermark.opacity = Number(e.target.value);
      const v = rootEl.querySelector('#wm-opacity-val');
      if (v) v.textContent = `${Math.round(state.pdfWatermark.opacity * 100)}%`;
      updateWmPreview();
    });
    rootEl.querySelector('#wm-angle')?.addEventListener('input', (e) => {
      state.pdfWatermark.angle = Number(e.target.value);
      const v = rootEl.querySelector('#wm-angle-val');
      if (v) v.textContent = `${state.pdfWatermark.angle}°`;
      updateWmPreview();
    });
    rootEl.querySelector('#wm-size')?.addEventListener('input', (e) => {
      state.pdfWatermark.fontSize = Number(e.target.value);
      const v = rootEl.querySelector('#wm-size-val');
      if (v) v.textContent = `${state.pdfWatermark.fontSize} pt`;
      updateWmPreview();
    });
    rootEl.querySelector('#wm-layout')?.addEventListener('change', (e) => {
      state.pdfWatermark.layout = e.target.value;
      render();
    });
    rootEl.querySelector('#wm-density')?.addEventListener('change', (e) => {
      state.pdfWatermark.density = e.target.value;
      updateWmPreview();
    });
    rootEl.querySelectorAll('[data-wm-color]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.pdfWatermark.color = btn.getAttribute('data-wm-color');
        render();
      });
    });
    rootEl.querySelector('#wm-color-picker')?.addEventListener('input', (e) => {
      state.pdfWatermark.color = e.target.value;
      updateWmPreview();
    });

    // PDF <-> Images controls
    rootEl.querySelectorAll('[data-img-subtab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.pdfImages.subTab = btn.getAttribute('data-img-subtab');
        render();
      });
    });
    rootEl.querySelector('#img-pagesize')?.addEventListener('change', (e) => { state.pdfImages.pageSize = e.target.value; });
    rootEl.querySelector('#img-margin')?.addEventListener('change', (e) => { state.pdfImages.marginMm = Number(e.target.value); });
    rootEl.querySelector('#img-fit')?.addEventListener('change', (e) => { state.pdfImages.fitMode = e.target.value; });
    rootEl.querySelector('#png-scale')?.addEventListener('change', (e) => { state.pdfImages.pngScale = Number(e.target.value); });
    rootEl.querySelector('#png-range')?.addEventListener('input', (e) => { state.pdfImages.pngRange = e.target.value; });

    // PDF Optimize controls
    rootEl.querySelector('#opt-mode')?.addEventListener('change', (e) => { state.pdfOptimize.mode = e.target.value; render(); });
    rootEl.querySelector('#opt-quality')?.addEventListener('input', (e) => { state.pdfOptimize.jpegQuality = Number(e.target.value); render(); });
    rootEl.querySelector('#opt-scale')?.addEventListener('change', (e) => { state.pdfOptimize.renderScale = Number(e.target.value); });
    rootEl.querySelector('#opt-clean-meta')?.addEventListener('change', (e) => { state.pdfOptimize.cleanMetadata = e.target.checked; });

    // Excel Merge controls
    rootEl.querySelector('#em-all-sheets')?.addEventListener('change', (e) => { state.excelMerge.includeAllSheets = e.target.checked; });
    rootEl.querySelector('#em-source-file')?.addEventListener('change', (e) => { state.excelMerge.addSourceFileCol = e.target.checked; });
    rootEl.querySelector('#em-source-sheet')?.addEventListener('change', (e) => { state.excelMerge.addSourceSheetCol = e.target.checked; });
    rootEl.querySelector('#em-norm-headers')?.addEventListener('change', (e) => { state.excelMerge.normalizeHeadersOpt = e.target.checked; });
    rootEl.querySelector('#em-dedup')?.addEventListener('change', (e) => { state.excelMerge.deduplicateRows = e.target.checked; });

    // Excel Split controls
    rootEl.querySelector('#es-sheet')?.addEventListener('change', (e) => {
      state.excelSplit.sheetIdx = Number(e.target.value);
      const sh = state.excelSplit.file?.sheets?.[state.excelSplit.sheetIdx];
      state.excelSplit.columnName = sh?.headers?.[0] || '';
      render();
    });
    rootEl.querySelector('#es-col')?.addEventListener('change', (e) => {
      state.excelSplit.columnName = e.target.value;
      render();
    });
    rootEl.querySelector('#es-pattern')?.addEventListener('change', (e) => { state.excelSplit.namePattern = e.target.value; });
    rootEl.querySelector('#es-sum-row')?.addEventListener('change', (e) => { state.excelSplit.addSummaryRow = e.target.checked; });

    // Excel Reconcile controls
    rootEl.querySelector('#rec-sheet-a')?.addEventListener('change', (e) => {
      state.excelReconcile.sheetIdxA = Number(e.target.value);
      autoMatchReconcileColumns();
      render();
    });
    rootEl.querySelector('#rec-sheet-b')?.addEventListener('change', (e) => {
      state.excelReconcile.sheetIdxB = Number(e.target.value);
      autoMatchReconcileColumns();
      render();
    });
    rootEl.querySelector('#rec-key-a')?.addEventListener('change', (e) => {
      state.excelReconcile.keyColumnA = e.target.value;
      state.excelReconcile.selectedCompareCols = state.excelReconcile.selectedCompareCols.filter((c) => c !== e.target.value);
      render();
    });
    rootEl.querySelector('#rec-key-b')?.addEventListener('change', (e) => {
      state.excelReconcile.keyColumnB = e.target.value;
      render();
    });
    rootEl.querySelectorAll('[data-rec-col]').forEach((cb) => {
      cb.addEventListener('change', (e) => {
        const col = cb.getAttribute('data-rec-col');
        if (e.target.checked) {
          if (!state.excelReconcile.selectedCompareCols.includes(col)) state.excelReconcile.selectedCompareCols.push(col);
        } else {
          state.excelReconcile.selectedCompareCols = state.excelReconcile.selectedCompareCols.filter((c) => c !== col);
        }
        render();
      });
    });
    rootEl.querySelector('#rec-ignore-space')?.addEventListener('change', (e) => { state.excelReconcile.ignoreCaseAndSpaces = e.target.checked; });
    rootEl.querySelector('#rec-tol')?.addEventListener('input', (e) => { state.excelReconcile.numericTolerance = Number(e.target.value) || 0; });
    rootEl.querySelectorAll('[data-rec-filter]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.excelReconcile.filterStatus = btn.getAttribute('data-rec-filter');
        render();
      });
    });

    // Download handlers
    rootEl.querySelector('[data-download="pdf-merge"]')?.addEventListener('click', () => {
      const r = state.pdfMerge.result;
      if (r) triggerDownload(r.bytes, r.filename, 'application/pdf');
    });
    rootEl.querySelectorAll('[data-download-split]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const f = state.pdfSplit.result?.files?.[Number(btn.getAttribute('data-download-split'))];
        if (f) triggerDownload(f.bytes, f.name, 'application/pdf');
      });
    });
    rootEl.querySelector('[data-download-split-zip]')?.addEventListener('click', () => {
      const files = state.pdfSplit.result?.files;
      if (files) downloadBatchZip(files, `PDF拆分结果_${files.length}个文件.zip`);
    });
    rootEl.querySelectorAll('[data-download-wm]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const f = state.pdfWatermark.result?.files?.[Number(btn.getAttribute('data-download-wm'))];
        if (f) triggerDownload(f.bytes, f.name, 'application/pdf');
      });
    });
    rootEl.querySelector('[data-download-wm-zip]')?.addEventListener('click', () => {
      const files = state.pdfWatermark.result?.files;
      if (files) downloadBatchZip(files, `PDF批量水印_${files.length}个文件.zip`);
    });
    rootEl.querySelector('[data-download="img2pdf"]')?.addEventListener('click', () => {
      const r = state.pdfImages.imgResult;
      if (r) triggerDownload(r.bytes, r.filename, 'application/pdf');
    });
    rootEl.querySelectorAll('[data-download-png]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const im = state.pdfImages.pngResult?.images?.[Number(btn.getAttribute('data-download-png'))];
        if (im) triggerDownload(im.bytes, im.name, 'image/png');
      });
    });
    rootEl.querySelector('[data-download-png-zip]')?.addEventListener('click', () => {
      const imgs = state.pdfImages.pngResult?.images;
      if (imgs) downloadBatchZip(imgs, `PDF导出PNG_${imgs.length}张.zip`);
    });
    rootEl.querySelectorAll('[data-download-opt]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const f = state.pdfOptimize.result?.files?.[Number(btn.getAttribute('data-download-opt'))];
        if (f) triggerDownload(f.bytes, f.name, 'application/pdf');
      });
    });
    rootEl.querySelector('[data-download-opt-zip]')?.addEventListener('click', () => {
      const files = state.pdfOptimize.result?.files;
      if (files) downloadBatchZip(files, `PDF压缩优化_${files.length}个文件.zip`);
    });
    rootEl.querySelector('[data-download="excel-merge"]')?.addEventListener('click', () => {
      const r = state.excelMerge.result;
      if (r) triggerDownload(r.bytes, r.filename, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
    rootEl.querySelectorAll('[data-download-es]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const f = state.excelSplit.result?.files?.[Number(btn.getAttribute('data-download-es'))];
        if (f) triggerDownload(f.bytes, f.name, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
      });
    });
    rootEl.querySelector('[data-download-es-zip]')?.addEventListener('click', () => {
      const files = state.excelSplit.result?.files;
      if (files) downloadBatchZip(files, `Excel按列拆分_${state.excelSplit.columnName}_${files.length}个表.zip`);
    });
    rootEl.querySelector('[data-download="excel-reconcile"]')?.addEventListener('click', () => {
      const r = state.excelReconcile.result;
      if (r) triggerDownload(r.bytes, r.filename, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    });
  }

  render();
}
