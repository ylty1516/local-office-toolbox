import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { sanitizeFilename, stripExtension } from './pdf-engine.js';

const FONT_NAME = 'Microsoft YaHei';

/**
 * Normalize Chinese/English header strings so minor whitespace or full-width diffs align cleanly.
 */
export function normalizeHeader(raw) {
  if (raw === null || raw === undefined) return '';
  return String(raw)
    .replace(/[\u3000\u00A0]/g, ' ')
    .replace(/（/g, '(')
    .replace(/）/g, ')')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Calculate Excel column display width accurately for Chinese double-width characters.
 */
function calcDisplayWidth(val) {
  if (val === null || val === undefined) return 0;
  const str = String(val);
  let w = 0;
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    w += code > 255 ? 2.15 : 1.05;
  }
  return w;
}

function applyAutoWidths(worksheet, minW = 11, maxW = 46) {
  worksheet.columns.forEach((col) => {
    let maxLen = minW;
    col.eachCell({ includeEmpty: false }, (cell) => {
      const val = cell.value;
      const text = typeof val === 'object' && val !== null && 'richText' in val
        ? val.richText.map((r) => r.text).join('')
        : val;
      const w = calcDisplayWidth(text) + 4;
      if (w > maxLen) maxLen = w;
    });
    col.width = Math.min(maxW, Math.max(minW, Math.ceil(maxLen)));
  });
}

function styleTableSheet(worksheet, headerBg = '1E3A8A') {
  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
    right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
  };
  const headerRow = worksheet.getRow(1);
  headerRow.height = 28;
  headerRow.eachCell((cell) => {
    cell.font = { name: FONT_NAME, size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${headerBg}` } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: false };
    cell.border = thinBorder;
  });

  for (let r = 2; r <= worksheet.rowCount; r++) {
    const row = worksheet.getRow(r);
    row.height = 22;
    row.eachCell({ includeEmpty: true }, (cell) => {
      if (!cell.font || !cell.font.name) {
        cell.font = { name: FONT_NAME, size: 10, color: { argb: 'FF0F172A' } };
      }
      if (!cell.alignment) {
        cell.alignment = { vertical: 'middle', horizontal: typeof cell.value === 'number' ? 'right' : 'left' };
      }
      cell.border = thinBorder;
    });
  }

  worksheet.views = [{ state: 'frozen', ySplit: 1 }];
  if (worksheet.columnCount > 0 && worksheet.rowCount > 0) {
    worksheet.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: 1, column: worksheet.columnCount },
    };
  }
  applyAutoWidths(worksheet);
}

/**
 * Decode CSV bytes cleanly (UTF-8 with/without BOM, falling back to GB18030 for Chinese Excel CSVs).
 */
function decodeCsvBytes(bytes) {
  let slice = bytes;
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    slice = bytes.subarray(3);
    return new TextDecoder('utf-8').decode(slice);
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(slice);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(slice);
    } catch {
      return new TextDecoder('utf-8').decode(slice);
    }
  }
}

/**
 * Read any .xlsx / .xls / .csv file into normalized sheet objects.
 */
export function readSpreadsheet(bytes, filename = 'data.xlsx') {
  const lower = String(filename).toLowerCase();
  let workbook;
  if (lower.endsWith('.csv')) {
    const csvText = decodeCsvBytes(bytes);
    workbook = XLSX.read(csvText, { type: 'string', raw: false });
  } else {
    workbook = XLSX.read(bytes, { type: 'array', cellDates: false });
  }

  const sheets = [];
  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;
    const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: false });
    if (!matrix.length) continue;

    // Find first non-empty row as header
    let headerIdx = 0;
    while (headerIdx < matrix.length && matrix[headerIdx].every((c) => String(c ?? '').trim() === '')) {
      headerIdx++;
    }
    if (headerIdx >= matrix.length) continue;

    const rawHeaders = matrix[headerIdx].map((h, idx) => {
      const s = String(h ?? '').trim();
      return s || `未命名列${idx + 1}`;
    });

    // Deduplicate identical header names within the same sheet
    const seen = new Map();
    const headers = rawHeaders.map((h) => {
      const cnt = seen.get(h) || 0;
      seen.set(h, cnt + 1);
      return cnt === 0 ? h : `${h}_${cnt + 1}`;
    });

    const rows = [];
    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const line = matrix[r];
      if (!line || line.every((c) => String(c ?? '').trim() === '')) continue;
      const obj = {};
      for (let c = 0; c < headers.length; c++) {
        obj[headers[c]] = c < line.length ? line[c] : '';
      }
      rows.push(obj);
    }

    sheets.push({
      name: sheetName,
      headers,
      rows,
    });
  }

  return {
    filename,
    sheets,
    totalRows: sheets.reduce((acc, s) => acc + s.rows.length, 0),
  };
}

/**
 * Parse numeric value safely (handles currency symbols like ¥1,280.50).
 */
function parseNumeric(val) {
  if (typeof val === 'number' && Number.isFinite(val)) return val;
  if (val === null || val === undefined) return null;
  const s = String(val).trim();
  if (!s) return null;
  const cleaned = s.replace(/[¥￥$,，\s]/g, '');
  if (!/^[-+]?(\d+\.?\d*|\.\d+)$/.test(cleaned)) return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

/**
 * 1. Multi-Workbook / Multi-Sheet Smart Merger
 */
export async function mergeWorkbooks(parsedFiles, options = {}, onProgress) {
  if (!parsedFiles || !parsedFiles.length) {
    throw new Error('请至少上传一个 Excel 或 CSV 文件');
  }
  const {
    includeAllSheets = true,
    addSourceFileCol = true,
    addSourceSheetCol = false,
    normalizeHeadersOpt = true,
    deduplicateRows = false,
  } = options;

  const masterCols = [];
  const colSet = new Set();
  const addCol = (c) => {
    if (!colSet.has(c)) {
      colSet.add(c);
      masterCols.push(c);
    }
  };

  if (addSourceFileCol) addCol('来源文件名');
  if (addSourceSheetCol) addCol('来源工作表');

  const mergedRows = [];
  const seenRowKeys = new Set();
  const stats = [];
  let totalSheets = 0;

  for (let i = 0; i < parsedFiles.length; i++) {
    const file = parsedFiles[i];
    onProgress?.(Math.round(((i + 0.5) / parsedFiles.length) * 70), `正在解析: ${file.filename}`);
    const targetSheets = includeAllSheets ? file.sheets : file.sheets.slice(0, 1);
    let fileRowCount = 0;

    for (const sheet of targetSheets) {
      totalSheets += 1;
      const headerMap = sheet.headers.map((orig) => ({
        orig,
        norm: normalizeHeadersOpt ? normalizeHeader(orig) : orig,
      }));
      for (const h of headerMap) {
        if (h.norm) addCol(h.norm);
      }

      for (const row of sheet.rows) {
        const out = {};
        if (addSourceFileCol) out['来源文件名'] = file.filename;
        if (addSourceSheetCol) out['来源工作表'] = sheet.name;
        for (const h of headerMap) {
          if (!h.norm) continue;
          const val = row[h.orig];
          if (out[h.norm] === undefined || out[h.norm] === '') {
            out[h.norm] = val ?? '';
          }
        }

        if (deduplicateRows) {
          const dataFingerprint = JSON.stringify(
            masterCols
              .filter((c) => c !== '来源文件名' && c !== '来源工作表')
              .map((c) => out[c] ?? '')
          );
          if (seenRowKeys.has(dataFingerprint)) continue;
          seenRowKeys.add(dataFingerprint);
        }

        mergedRows.push(out);
        fileRowCount += 1;
      }
    }

    stats.push({
      filename: file.filename,
      sheets: targetSheets.length,
      rows: fileRowCount,
    });
  }

  if (!mergedRows.length) {
    throw new Error('所选文件中未读取到有效数据行');
  }

  onProgress?.(82, '正在生成带样式的汇总 Excel (.xlsx)...');
  const wb = new ExcelJS.Workbook();
  wb.creator = '极速离线办公箱';
  wb.created = new Date();

  const ws = wb.addWorksheet('合并总表');
  ws.addRow(masterCols);
  for (let r = 0; r < mergedRows.length; r++) {
    const rowObj = mergedRows[r];
    const excelRow = ws.addRow(masterCols.map((c) => rowObj[c] ?? ''));
    if (r % 2 === 1) {
      excelRow.eachCell({ includeEmpty: true }, (cell) => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      });
    }
  }
  styleTableSheet(ws, '1E3A8A');

  // Summary Sheet
  const sumWs = wb.addWorksheet('合并来源统计');
  sumWs.addRow(['来源文件名', '合并工作表数', '提取数据行数']);
  for (const st of stats) {
    sumWs.addRow([st.filename, st.sheets, st.rows]);
  }
  sumWs.addRow(['合计', totalSheets, mergedRows.length]);
  styleTableSheet(sumWs, '065F46');
  const totalRow = sumWs.getRow(sumWs.rowCount);
  totalRow.eachCell((cell) => {
    cell.font = { name: FONT_NAME, size: 10.5, bold: true, color: { argb: 'FF065F46' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFDF5' } };
  });

  const buffer = await wb.xlsx.writeBuffer();
  onProgress?.(100, '合并完成');

  return {
    bytes: new Uint8Array(buffer),
    headers: masterCols,
    previewRows: mergedRows.slice(0, 60),
    totalRows: mergedRows.length,
    totalSheets,
    sourceCount: parsedFiles.length,
    stats,
  };
}

/**
 * 2A. Analyze groups for Split by Column preview.
 */
export function analyzeSplitGroups(sheet, columnName) {
  if (!sheet || !columnName) return [];
  const map = new Map();
  for (const row of sheet.rows) {
    const raw = row[columnName];
    const key = String(raw ?? '').trim() || '未分类';
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(row);
  }
  return Array.from(map.entries())
    .map(([key, rows]) => ({ key, count: rows.length, rows }))
    .sort((a, b) => b.count - a.count);
}

/**
 * 2B. Split One Excel into Many Formatted .xlsx Workbooks by Column.
 */
export async function splitWorkbookByColumn(sheet, filename, options = {}, onProgress) {
  const {
    columnName,
    namePattern = 'prefix', // 'prefix' -> {base}_{group}.xlsx | 'groupOnly' -> {group}.xlsx
    addSummaryRow = true,
  } = options;

  if (!sheet || !sheet.rows.length) throw new Error('工作表没有可拆分的数据');
  if (!columnName || !sheet.headers.includes(columnName)) throw new Error('请选择有效的拆分依据列');

  const groups = analyzeSplitGroups(sheet, columnName);
  const base = sanitizeFilename(stripExtension(filename));
  const files = [];

  for (let i = 0; i < groups.length; i++) {
    const grp = groups[i];
    onProgress?.(Math.round(((i + 0.5) / groups.length) * 95), `正在生成拆分表: ${grp.key}`);

    const wb = new ExcelJS.Workbook();
    wb.creator = '极速离线办公箱';
    wb.created = new Date();
    const safeSheetTitle = sanitizeFilename(grp.key).slice(0, 30) || 'Sheet1';
    const ws = wb.addWorksheet(safeSheetTitle);

    ws.addRow(sheet.headers);
    for (let r = 0; r < grp.rows.length; r++) {
      const rowObj = grp.rows[r];
      const excelRow = ws.addRow(sheet.headers.map((h) => rowObj[h] ?? ''));
      if (r % 2 === 1) {
        excelRow.eachCell({ includeEmpty: true }, (cell) => {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        });
      }
    }

    if (addSummaryRow && grp.rows.length > 0) {
      const sums = sheet.headers.map((h, idx) => {
        if (idx === 0) return `合计 (${grp.rows.length} 条)`;
        // Detect if column is purely numeric (skip ID-like columns such as 订单号/工号/手机号)
        if (/号|编号|电话|手机|日期|时间|编码|ID/i.test(h)) return '';
        let numCount = 0;
        let sum = 0;
        for (const r of grp.rows) {
          const n = parseNumeric(r[h]);
          if (n !== null) {
            numCount += 1;
            sum += n;
          }
        }
        return numCount > 0 && numCount >= grp.rows.length * 0.7 ? Number(sum.toFixed(2)) : '';
      });
      const sumRow = ws.addRow(sums);
      sumRow.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF065F46' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFDF5' } };
      });
    }

    styleTableSheet(ws, '065F46');
    const buffer = await wb.xlsx.writeBuffer();
    const safeGrp = sanitizeFilename(grp.key);
    const outName = namePattern === 'groupOnly' ? `${safeGrp}.xlsx` : `${base}_${safeGrp}.xlsx`;
    files.push({
      groupKey: grp.key,
      name: outName,
      rowCount: grp.rows.length,
      bytes: new Uint8Array(buffer),
    });
  }

  onProgress?.(100, '按列拆分完成');
  return {
    files,
    totalGroups: groups.length,
    totalRows: sheet.rows.length,
  };
}

/**
 * 3. Two-Table Smart Reconciliation / Diff (两表对账查重)
 */
export async function reconcileTables(sheetA, sheetB, options = {}, onProgress) {
  const {
    keyColumnA,
    keyColumnB,
    compareColumns = [], // [{ colA, colB, label }]
    ignoreCaseAndSpaces = true,
    numericTolerance = 0,
    labelA = '表A',
    labelB = '表B',
  } = options;

  if (!sheetA || !sheetB) throw new Error('请同时上传表 A 和表 B');
  if (!keyColumnA || !keyColumnB) throw new Error('请为两张表分别选择用于对账的主键列');

  onProgress?.(15, '正在构建主键索引与查重...');
  const normKey = (v) => {
    const s = String(v ?? '').trim();
    return ignoreCaseAndSpaces ? s.replace(/\s+/g, '').toLowerCase() : s;
  };

  const indexTable = (sheet, keyCol, tableLabel) => {
    const map = new Map();
    const dups = [];
    sheet.rows.forEach((row, idx) => {
      const rawKey = String(row[keyCol] ?? '').trim();
      const k = normKey(rawKey);
      if (!k) return;
      if (map.has(k)) {
        const entry = map.get(k);
        entry.rowNumbers.push(idx + 2);
        entry.extraRows.push(row);
      } else {
        map.set(k, { rawKey, row, rowNumbers: [idx + 2], extraRows: [] });
      }
    });
    for (const entry of map.values()) {
      if (entry.rowNumbers.length > 1) {
        dups.push({
          table: tableLabel,
          key: entry.rawKey,
          count: entry.rowNumbers.length,
          rows: entry.rowNumbers.join(', '),
        });
      }
    }
    return { map, dups };
  };

  const idxA = indexTable(sheetA, keyColumnA, labelA);
  const idxB = indexTable(sheetB, keyColumnB, labelB);

  // Determine effective compare columns
  const effectiveCols = compareColumns.length
    ? compareColumns
    : sheetA.headers
        .filter((h) => h !== keyColumnA && sheetB.headers.includes(h))
        .map((h) => ({ colA: h, colB: h, label: h }));

  const tol = Math.max(0, Number(numericTolerance) || 0);
  const allKeys = [];
  const seen = new Set();
  for (const k of idxA.map.keys()) {
    seen.add(k);
    allKeys.push(k);
  }
  for (const k of idxB.map.keys()) {
    if (!seen.has(k)) {
      seen.add(k);
      allKeys.push(k);
    }
  }

  onProgress?.(45, '正在逐行比对字段差异...');
  const records = [];
  const colTotals = effectiveCols.map((c) => ({
    label: c.label,
    isNumeric: false,
    sumA: 0,
    sumB: 0,
  }));

  let countMatch = 0;
  let countDiff = 0;
  let countOnlyA = 0;
  let countOnlyB = 0;

  for (const k of allKeys) {
    const aEntry = idxA.map.get(k);
    const bEntry = idxB.map.get(k);
    const displayKey = aEntry ? aEntry.rawKey : bEntry.rawKey;

    if (aEntry && !bEntry) {
      countOnlyA += 1;
      const colData = effectiveCols.map((c, ci) => {
        const va = aEntry.row[c.colA] ?? '';
        const na = parseNumeric(va);
        if (na !== null) {
          colTotals[ci].isNumeric = true;
          colTotals[ci].sumA += na;
        }
        return { label: c.label, valA: va, valB: '', diff: na !== null ? -na : '', changed: false };
      });
      records.push({
        status: '仅表A有',
        statusCode: 'only-a',
        key: displayKey,
        note: `仅存在于 ${labelA}，${labelB} 缺失`,
        cols: colData,
      });
    } else if (!aEntry && bEntry) {
      countOnlyB += 1;
      const colData = effectiveCols.map((c, ci) => {
        const vb = bEntry.row[c.colB] ?? '';
        const nb = parseNumeric(vb);
        if (nb !== null) {
          colTotals[ci].isNumeric = true;
          colTotals[ci].sumB += nb;
        }
        return { label: c.label, valA: '', valB: vb, diff: nb !== null ? nb : '', changed: false };
      });
      records.push({
        status: '仅表B有',
        statusCode: 'only-b',
        key: displayKey,
        note: `仅存在于 ${labelB}，${labelA} 缺失`,
        cols: colData,
      });
    } else {
      const diffs = [];
      const colData = effectiveCols.map((c, ci) => {
        const va = aEntry.row[c.colA] ?? '';
        const vb = bEntry.row[c.colB] ?? '';
        const na = parseNumeric(va);
        const nb = parseNumeric(vb);
        let changed = false;
        let diffVal = '';

        if (na !== null && nb !== null) {
          colTotals[ci].isNumeric = true;
          colTotals[ci].sumA += na;
          colTotals[ci].sumB += nb;
          const delta = Number((nb - na).toFixed(4));
          diffVal = delta;
          if (Math.abs(delta) > tol) {
            changed = true;
            diffs.push(`${c.label}: ${na} → ${nb} (差额 ${delta > 0 ? '+' : ''}${delta})`);
          }
        } else {
          if (na !== null) { colTotals[ci].isNumeric = true; colTotals[ci].sumA += na; }
          if (nb !== null) { colTotals[ci].isNumeric = true; colTotals[ci].sumB += nb; }
          const sa = ignoreCaseAndSpaces ? String(va).trim().toLowerCase() : String(va).trim();
          const sb = ignoreCaseAndSpaces ? String(vb).trim().toLowerCase() : String(vb).trim();
          if (sa !== sb) {
            changed = true;
            diffVal = '文本不一致';
            diffs.push(`${c.label}: "${va}" → "${vb}"`);
          }
        }
        return { label: c.label, valA: va, valB: vb, diff: diffVal, changed };
      });

      if (diffs.length > 0) {
        countDiff += 1;
        records.push({
          status: '数值有差异',
          statusCode: 'diff',
          key: displayKey,
          note: diffs.join('；'),
          cols: colData,
        });
      } else {
        countMatch += 1;
        records.push({
          status: '完全一致',
          statusCode: 'match',
          key: displayKey,
          note: '各项核对一致',
          cols: colData,
        });
      }
    }
  }

  // Sort discrepancies first for clarity
  const rank = { diff: 0, 'only-a': 1, 'only-b': 2, match: 3 };
  records.sort((a, b) => rank[a.statusCode] - rank[b.statusCode]);

  const dupRecords = [...idxA.dups, ...idxB.dups];
  const summary = {
    labelA,
    labelB,
    keyLabel: keyColumnA === keyColumnB ? keyColumnA : `${keyColumnA} ↔ ${keyColumnB}`,
    totalA: sheetA.rows.length,
    totalB: sheetB.rows.length,
    totalUniqueKeys: allKeys.length,
    match: countMatch,
    diff: countDiff,
    onlyA: countOnlyA,
    onlyB: countOnlyB,
    dupA: idxA.dups.length,
    dupB: idxB.dups.length,
    numericTotals: colTotals.filter((t) => t.isNumeric).map((t) => ({
      label: t.label,
      sumA: Number(t.sumA.toFixed(2)),
      sumB: Number(t.sumB.toFixed(2)),
      netDiff: Number((t.sumB - t.sumA).toFixed(2)),
    })),
  };

  // Build color-coded reconciliation Excel workbook
  onProgress?.(76, '正在生成彩色标注对账报表 (.xlsx)...');
  const wb = new ExcelJS.Workbook();
  wb.creator = '极速离线办公箱';
  wb.created = new Date();

  // Sheet 1: Executive Summary
  const wsSum = wb.addWorksheet('对账汇总');
  wsSum.addRow(['核对项目', '数值 / 说明']);
  wsSum.addRow(['表 A (基准表)', labelA]);
  wsSum.addRow(['表 B (核对表)', labelB]);
  wsSum.addRow(['对账主键列', summary.keyLabel]);
  wsSum.addRow(['表 A 总行数', summary.totalA]);
  wsSum.addRow(['表 B 总行数', summary.totalB]);
  wsSum.addRow(['完全一致 (条)', summary.match]);
  wsSum.addRow(['数值/内容有差异 (条)', summary.diff]);
  wsSum.addRow(['仅表 A 有 (条)', summary.onlyA]);
  wsSum.addRow(['仅表 B 有 (条)', summary.onlyB]);
  wsSum.addRow(['表内重复主键 (组)', summary.dupA + summary.dupB]);
  for (const nt of summary.numericTotals) {
    wsSum.addRow([`【${nt.label}】表A合计 / 表B合计 / 净差额`, `${nt.sumA} / ${nt.sumB} / ${nt.netDiff >= 0 ? '+' : ''}${nt.netDiff}`]);
  }
  styleTableSheet(wsSum, '1E3A8A');
  // Highlight KPI rows in summary
  const summaryColorMap = {
    7: { bg: 'FFECFDF5', fg: 'FF065F46' },
    8: { bg: 'FFFFFBEB', fg: 'FFB45309' },
    9: { bg: 'FFEFF6FF', fg: 'FF1D4ED8' },
    10: { bg: 'FFFEF2F2', fg: 'FFB91C1C' },
  };
  Object.entries(summaryColorMap).forEach(([rowIdx, colors]) => {
    const r = wsSum.getRow(Number(rowIdx));
    r.eachCell((cell) => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: colors.bg } };
      cell.font = { name: FONT_NAME, size: 10.5, bold: true, color: { argb: colors.fg } };
    });
  });

  // Helper to populate detail sheet
  const detailHeaders = ['对账状态', `主键(${summary.keyLabel})`, '差异说明'];
  for (const c of effectiveCols) {
    detailHeaders.push(`${c.label}(表A)`, `${c.label}(表B)`, `${c.label}(差额)`);
  }

  const populateDetailSheet = (sheetName, subset) => {
    const ws = wb.addWorksheet(sheetName);
    ws.addRow(detailHeaders);

    const statusStyle = {
      match: { rowBg: 'FFECFDF5', badgeFg: 'FF065F46' },
      diff: { rowBg: 'FFFFFBEB', badgeFg: 'FFB45309' },
      'only-a': { rowBg: 'FFEFF6FF', badgeFg: 'FF1D4ED8' },
      'only-b': { rowBg: 'FFFEF2F2', badgeFg: 'FFB91C1C' },
    };

    for (const rec of subset) {
      const rowValues = [rec.status, rec.key, rec.note];
      for (const cd of rec.cols) {
        rowValues.push(cd.valA, cd.valB, cd.diff);
      }
      const excelRow = ws.addRow(rowValues);
      const st = statusStyle[rec.statusCode];
      excelRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: st.rowBg } };
        cell.font = {
          name: FONT_NAME,
          size: 10,
          bold: colNumber === 1,
          color: { argb: colNumber === 1 ? st.badgeFg : 'FF0F172A' },
        };
      });

      // Highlight individual changed cells prominently
      rec.cols.forEach((cd, idx) => {
        if (cd.changed) {
          const baseCol = 4 + idx * 3;
          [baseCol, baseCol + 1, baseCol + 2].forEach((colNum) => {
            const cell = excelRow.getCell(colNum);
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDE68A' } };
            cell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FFB91C1C' } };
          });
        }
      });
    }

    styleTableSheet(ws, '1E3A8A');
  };

  populateDetailSheet('对账明细(全量标注)', records);
  const diffOnly = records.filter((r) => r.statusCode !== 'match');
  populateDetailSheet('仅差异与异常项', diffOnly);

  if (dupRecords.length > 0) {
    const wsDup = wb.addWorksheet('表内重复主键');
    wsDup.addRow(['所属表格', '重复主键值', '出现次数', '所在行号']);
    for (const d of dupRecords) {
      const r = wsDup.addRow([d.table, d.key, d.count, d.rows]);
      r.eachCell((cell) => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF1F2' } };
        cell.font = { name: FONT_NAME, size: 10, color: { argb: 'FF9F1239' } };
      });
    }
    styleTableSheet(wsDup, 'BE123C');
  }

  const buffer = await wb.xlsx.writeBuffer();
  onProgress?.(100, '对账完成');

  return {
    bytes: new Uint8Array(buffer),
    summary,
    records,
    compareColumns: effectiveCols,
    dupRecords,
  };
}
