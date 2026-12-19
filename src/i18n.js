/**
 * 极速离线办公箱 / LocalBox Studio — Bilingual i18n Module (ZH + EN)
 * Auto-detects ?lang=en|zh query param -> saved localStorage preference -> browser language.
 * Defaults to 'zh' for zh* locales and 'en' for global browsers.
 */

const LANG_STORAGE_KEY = 'localbox_lang_v1';

export function detectInitialLang() {
  try {
    const params = new URLSearchParams(window.location.search);
    const q = (params.get('lang') || '').toLowerCase();
    if (q === 'en' || q === 'zh') return q;
  } catch {}
  try {
    const saved = localStorage.getItem(LANG_STORAGE_KEY);
    if (saved === 'en' || saved === 'zh') return saved;
  } catch {}
  try {
    const nav = (navigator.language || navigator.userLanguage || 'zh').toLowerCase();
    return nav.startsWith('zh') ? 'zh' : 'en';
  } catch {
    return 'zh';
  }
}

export function saveLang(lang) {
  try {
    localStorage.setItem(LANG_STORAGE_KEY, lang);
  } catch {}
}

export const DICT = {
  zh: {
    docTitle: '极速离线办公箱 — 100% 本地离线 PDF + Excel 批量处理工具箱',
    brandName: '极速离线办公箱',
    brandSub: '100% 本地离线 · 零上传',
    groupPdf: 'PDF 离线工具箱',
    groupExcel: 'Excel 离线工具箱',
    catPdf: 'PDF 离线引擎',
    catExcel: 'Excel 离线引擎',
    btnDemo: '一键加载示例文件体验',
    privacyBadge: '100% 本地处理 · 零上传',
    badgePro: '专业版已激活',
    badgeFree: '免费体验版',
    descPro: '已解锁无限文件批量处理、完整 ZIP 导出与全部高级特性。',
    descFree: (limit) => `当前每批限 ${limit} 个文件。一次买断，永久告别 WPS/Adobe 年费！`,
    btnManagePro: '管理激活状态 / 桌面版',
    btnUnlockPro: '解锁专业版 / 输入激活码',
    builtInProNote: '离线专业版授权 · 永久有效',
    linkDesktopPro: '获取 Windows 桌面专业版 (.exe)',
    limitBarPro: (n) => `专业版已激活：已选 <strong>${n}</strong> 个文件（无数量限制）`,
    limitBarProRight: '100% 本地内存运算',
    limitBarFree: (n, lim) => `免费体验版：已选 <strong>${n} / ${lim}</strong> 个文件`,
    limitBarUpgrade: '升级解锁无限批量',
    btnClear: '清空列表',
    btnDownload: '下载',
    btnDownloadSingle: '单独下载',
    btnPackZip: (n) => `打包全部 ${n} 个为 ZIP`,
    btnPackZipPro: (n) => `打包全部 ${n} 个为 ZIP (专业版)`,
    btnPackPngZip: '打包全部 PNG 为 ZIP',
    modalTitle: '解锁「极速离线办公箱」专业版',
    modalSub: '一次买断 · 永久本地离线使用 · 告别 WPS / Adobe 年度订阅',
    modalFeat1: '<strong>无限文件批量处理</strong>（突破 3 文件限制）',
    modalFeat2: '<strong>一键完整 ZIP 打包</strong>（拆分/水印/转图全量导出）',
    modalFeat3: '<strong>Windows 独立桌面 .exe</strong>（轻松处理百表与大体积 PDF）',
    modalFeat4: '<strong>离线网页专业版</strong>（单文件双击即用，断网无忧）',
    modalCta: '获取专业版激活码 & 桌面安装包',
    modalKeyLabel: '已有专业版激活码？在此离线验证解锁（支持 QZ-OFF-* 与全家桶 QZ-ALL-*）：',
    modalKeyPlaceholder: '粘贴激活码，例如 QZ-OFF-XXXXXXXX-...',
    modalActivate: '验证激活',
    modalDeactivate: '退出激活',
    modalActivePrefix: '当前已激活：',
    // Tools metadata
    tools: {
      'pdf-merge': { name: 'PDF 合并', hint: '拖拽排序 · 自定义页码范围', title: 'PDF 多文件合并', subtitle: '拖拽调整顺序，可为每个 PDF 单独指定合并页码范围（如 1-3, 5），纯本地毫秒合并。' },
      'pdf-split': { name: 'PDF 拆分提取', hint: '按范围 / 每N页 / 逐页ZIP', title: 'PDF 拆分与页码提取', subtitle: '支持按自定义页码分段、每 N 页均分或逐页拆分为独立 PDF 并一键打包 ZIP。' },
      'pdf-watermark': { name: '批量中文水印', hint: '斜向平铺 · 全中文字体支持', title: 'PDF 批量斜向中文水印', subtitle: '完整支持中文汉字与符号，自定义透明度、旋转角度、字号颜色与平铺密度，实时预览效果。' },
      'pdf-images': { name: '图片 ↔ PDF', hint: '图片转A4 / PDF转高清PNG', title: '图片转 A4 PDF & PDF 转高清 PNG', subtitle: '将多张 JPG/PNG 照片与凭证批量合成 A4 PDF，或将 PDF 逐页导出为超清 PNG 图片。' },
      'pdf-optimize': { name: '压缩与隐私清理', hint: '体积压缩 · 抹除作者元数据', title: 'PDF 体积优化 & 元数据隐私清理', subtitle: '一键查看并彻底清除作者/软件/创建日期等隐私元数据，同时支持无损结构优化与图像深度压缩。' },
      'excel-merge': { name: '多表智能合并', hint: '多文件多Sheet · 自动加来源列', title: 'Excel / CSV 多表智能合并', subtitle: '批量合并多个工作簿与多工作表为一个带样式汇总 .xlsx，自动归一化表头并添加「来源文件名」列。' },
      'excel-split': { name: '按列拆分多表', hint: '按部门/区域一键拆分ZIP', title: 'Excel 按列一键拆分为多个工作簿', subtitle: '选择「部门 / 区域 / 销售员」等分组列，自动拆分为多个带表头与汇总行的独立 .xlsx 并打包 ZIP。' },
      'excel-reconcile': { name: '两表对账查重', hint: '差异高亮 · 自动输出彩色报表', title: 'Excel 两表智能对账 / 查重对比', subtitle: '选择主键列（订单号/工号/姓名）秒级核对表 A 与表 B，自动查重并导出四色标注对账 .xlsx。' },
    },
    execPdfMerge: '立即合并为单个 PDF',
    execPdfSplit: '开始拆分 PDF',
    execPdfWm: '批量添加中文水印',
    execImg2Pdf: '合成 PDF 文档',
    execPdf2Png: '导出高清 PNG 图片',
    execPdfOpt: '执行压缩与隐私清理',
    execExcelMerge: '一键智能合并为汇总 .xlsx',
    execExcelSplit: '一键拆分为多个格式化 .xlsx',
    execExcelRec: '立即执行两表智能对账并生成彩色报表',
    dropPdfMergeTitle: '点击选择或拖入多个 PDF 文件',
    dropPdfMergeSub: '支持拖拽调整合并顺序，并为每个 PDF 单独填写页码范围（如 1-3, 5；留空合并全部页）',
    dropPdfSplitTitle: '点击或拖入单个 PDF 文件',
    dropPdfWmTitle: '点击或拖入 PDF（支持批量）',
    dropImgTitle: '选择或拖入 JPG / PNG / WebP 图片',
    dropPdfOptTitle: '点击或拖入 PDF（支持批量优化）',
    dropExcelMergeTitle: '点击或拖入多个 .xlsx / .xls / .csv 文件',
    dropExcelSplitTitle: '点击或拖入需要按列拆分的表格',
    dropRecA: '点击或拖入表 A',
    dropRecB: '点击或拖入表 B',
    tabImg2Pdf: '图片批量转 A4 PDF',
    tabPdf2Png: 'PDF 逐页转高清 PNG',
    kpiMatch: '完全一致',
    kpiDiff: '数值/内容有差异',
    kpiOnlyA: '仅表 A 有',
    kpiOnlyB: '仅表 B 有',
    kpiDups: '表内重复主键',
    filterAll: '全部',
  },
  en: {
    docTitle: 'LocalBox Studio — 100% Offline Privacy-First PDF + Excel Batch Toolkit',
    brandName: 'LocalBox Studio',
    brandSub: '100% Offline · Zero Uploads',
    groupPdf: 'PDF Local Toolkit',
    groupExcel: 'Excel Batch Toolkit',
    catPdf: 'PDF Local Engine',
    catExcel: 'Excel Local Engine',
    btnDemo: 'Load Sample Files',
    privacyBadge: '100% Local · 0 Bytes Uploaded',
    badgePro: 'Pro Unlocked',
    badgeFree: 'Free Demo',
    descPro: 'Unlimited batch processing, full ZIP exports & all advanced features unlocked.',
    descFree: (limit) => `Free tier allows up to ${limit} files/batch. One-time purchase — no monthly PDF subscriptions!`,
    btnManagePro: 'License & Desktop Pro',
    btnUnlockPro: 'Unlock Pro / Enter Key',
    builtInProNote: 'Offline Pro License · Lifetime',
    linkDesktopPro: 'Get Windows Desktop Pro (.exe)',
    limitBarPro: (n) => `Pro Active: <strong>${n}</strong> file(s) selected (Unlimited)`,
    limitBarProRight: '100% In-Memory Local Processing',
    limitBarFree: (n, lim) => `Free Demo: <strong>${n} / ${lim}</strong> files selected`,
    limitBarUpgrade: 'Unlock Unlimited',
    btnClear: 'Clear List',
    btnDownload: 'Download',
    btnDownloadSingle: 'Download',
    btnPackZip: (n) => `Download All ${n} Files as ZIP`,
    btnPackZipPro: (n) => `Download All ${n} as ZIP (Pro)`,
    btnPackPngZip: 'Download All PNGs as ZIP',
    modalTitle: 'Unlock LocalBox Studio Pro',
    modalSub: 'One-time purchase · Lifetime offline use · Replace Adobe / WPS subscriptions',
    modalFeat1: '<strong>Unlimited Batch Files</strong> (no 3-file cap)',
    modalFeat2: '<strong>Full Multi-File ZIP Export</strong> (Split / Watermark / PNG)',
    modalFeat3: '<strong>Windows Standalone .exe</strong> (handles 100+ workbooks & huge PDFs)',
    modalFeat4: '<strong>Single-File Offline Web Pro</strong> (works air-gapped via file://)',
    modalCta: 'Get Pro License Key & Desktop .exe',
    modalKeyLabel: 'Already have a Pro license key? Verify offline (QZ-OFF-* or QZ-ALL-*):',
    modalKeyPlaceholder: 'Paste license key, e.g. QZ-OFF-XXXXXXXX-...',
    modalActivate: 'Verify & Activate',
    modalDeactivate: 'Deactivate',
    modalActivePrefix: 'Active License: ',
    tools: {
      'pdf-merge': { name: 'Merge PDFs', hint: 'Drag reorder · Page ranges', title: 'Merge Multiple PDFs', subtitle: 'Drag to reorder files and optionally specify custom page ranges per file (e.g. 1-3, 5) — 100% local.' },
      'pdf-split': { name: 'Split / Extract', hint: 'By range / Every N / ZIP', title: 'Split & Extract PDF Pages', subtitle: 'Split by custom page range groups, every N pages, or extract individual pages into a ZIP archive.' },
      'pdf-watermark': { name: 'Batch Watermark', hint: 'Diagonal tiled · CJK + UTF-8', title: 'Batch Diagonal Text Watermark', subtitle: 'Full Unicode & CJK character support with custom opacity, angle, font size, color, density & live preview.' },
      'pdf-images': { name: 'Images ↔ PDF', hint: 'Img to A4 PDF / PDF to PNG', title: 'Images to A4 PDF & PDF to High-DPI PNG', subtitle: 'Combine JPG/PNG/WebP into A4 Portrait/Landscape PDFs, or render PDF pages to crisp PNG images.' },
      'pdf-optimize': { name: 'Compress & Clean', hint: 'Shrink size · Wipe metadata', title: 'PDF Compress & Metadata Privacy Cleaner', subtitle: 'Inspect and completely wipe Author, Creator, Producer & Date metadata; lossless or strong image compression.' },
      'excel-merge': { name: 'Smart Merge Excel', hint: 'Multi-file/sheet · Source col', title: 'Multi-Workbook / Multi-Sheet Smart Merger', subtitle: 'Combine multiple .xlsx/.xls/.csv files into one styled workbook with normalized headers & source filename column.' },
      'excel-split': { name: 'Split by Column', hint: 'Dept/Region -> styled ZIP', title: 'Split One Excel into Many Workbooks by Column', subtitle: 'Split a master table by Department, Region, or Owner into formatted .xlsx files with summary rows & ZIP.' },
      'excel-reconcile': { name: '2-Table Reconcile', hint: 'Color-coded diff & dedup', title: 'Two-Table Smart Reconciliation & Diff', subtitle: 'Compare Table A vs Table B by Key Column, flag duplicate keys, and export a 4-color reconciliation .xlsx.' },
    },
    execPdfMerge: 'Merge into Single PDF',
    execPdfSplit: 'Split PDF Now',
    execPdfWm: 'Apply Batch Watermark',
    execImg2Pdf: 'Build A4 PDF',
    execPdf2Png: 'Render High-DPI PNGs',
    execPdfOpt: 'Optimize & Clean Metadata',
    execExcelMerge: 'Smart Merge to Styled .xlsx',
    execExcelSplit: 'Split into Formatted .xlsx Files',
    execExcelRec: 'Run Smart Reconciliation & Export .xlsx',
    dropPdfMergeTitle: 'Click or drop multiple PDF files here',
    dropPdfMergeSub: 'Drag items to reorder; optionally set custom page ranges (e.g. 1-3, 5; blank = all pages)',
    dropPdfSplitTitle: 'Click or drop a single PDF file',
    dropPdfWmTitle: 'Click or drop PDFs (batch supported)',
    dropImgTitle: 'Select or drop JPG / PNG / WebP images',
    dropPdfOptTitle: 'Click or drop PDFs to compress & scrub metadata',
    dropExcelMergeTitle: 'Click or drop multiple .xlsx / .xls / .csv files',
    dropExcelSplitTitle: 'Click or drop a master spreadsheet to split',
    dropRecA: 'Click or drop Table A (Baseline)',
    dropRecB: 'Click or drop Table B (Counterpart)',
    tabImg2Pdf: 'Images to A4 PDF',
    tabPdf2Png: 'PDF Pages to PNG',
    kpiMatch: 'Exact Match',
    kpiDiff: 'Value Diff',
    kpiOnlyA: 'Only in Table A',
    kpiOnlyB: 'Only in Table B',
    kpiDups: 'Duplicate Keys',
    filterAll: 'All',
  },
};
