import ExcelJS from 'exceljs';
import { fmtDateOnly } from './db.ts';

// Unified Green Excel Theme used consistently across EVERY export in WebGudang
export const EXCEL_GREEN = {
  titleFill: 'FF274E13',       // Deep Forest Green banner
  subtitleFill: 'FFE2EFDA',    // Soft Mint Green subtitle / accent
  subtitleText: 'FF1F3B12',
  headerFill: 'FF375623',      // Primary Olive-Forest Green table header
  headerBorder: 'FF274E13',
  zebraFill: 'FFF4F9F0',       // Subtle sage zebra row
  totalFill: 'FFC6E0B4',       // Soft Green TOTAL footer row
  gridBorder: 'FFBFCEB5',      // Clean light green-gray cell border
  darkBorder: 'FF274E13',
  textDark: 'FF0F172A',
  textWhite: 'FFFFFFFF',
  pctGrayFill: 'FFBFBFBF',
  pctOkBlue: 'FF0070C0',
  pctLowRed: 'FFC00000',
};

export interface ExcelColumnDef {
  header: string;
  key: string;
  width?: number;
  numFmt?: string;
  align?: 'left' | 'right' | 'center';
}

export async function buildStyledWorkbookBuffer(options: {
  sheetName: string;
  title: string;
  subtitle?: string;
  columns: ExcelColumnDef[];
  rows: Array<Record<string, unknown>>;
}): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'WebGudang';
  wb.created = new Date();

  const safeSheetName = options.sheetName.replace(/[\\/*?:[\]]/g, ' ').trim().slice(0, 31) || 'Data';
  const ws = wb.addWorksheet(safeSheetName, {
    views: [{ state: 'frozen', ySplit: 3 }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      paperSize: 9, // A4
    },
  });

  const colCount = Math.max(1, options.columns.length);

  // Row 1: Title Banner (Deep Forest Green)
  ws.mergeCells(1, 1, 1, colCount);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = options.title;
  titleCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: EXCEL_GREEN.textWhite } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.titleFill } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 28;

  // Row 2: Subtitle / Export Stamp / Template note (Soft Mint Green)
  ws.mergeCells(2, 1, 2, colCount);
  const subCell = ws.getCell(2, 1);
  const todayFormatted = fmtDateOnly(new Date().toISOString().slice(0, 10));
  subCell.value =
    options.subtitle ||
    `Diekspor pada ${todayFormatted} · File ini juga dapat digunakan langsung sebagai template import (jangan ubah judul kolom di baris 3).`;
  subCell.font = { name: 'Calibri', size: 9.5, italic: true, color: { argb: EXCEL_GREEN.subtitleText } };
  subCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.subtitleFill } };
  subCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(2).height = 20;

  // Row 3: Column Headers (Consistent Green Header)
  const headerRow = ws.getRow(3);
  headerRow.height = 24;
  options.columns.forEach((col, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = col.header;
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: EXCEL_GREEN.textWhite } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.headerFill } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: col.align === 'right' ? 'right' : col.align === 'center' ? 'center' : 'left',
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
      bottom: { style: 'medium', color: { argb: EXCEL_GREEN.headerBorder } },
      left: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
      right: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
    };
  });

  // Track max text width per column for auto-sizing
  const maxLengths = options.columns.map((c) => c.header.length + 3);

  // Row 4+: Data Rows
  options.rows.forEach((rowObj, rowIdx) => {
    const excelRow = ws.getRow(4 + rowIdx);
    excelRow.height = 20;
    const isEven = rowIdx % 2 === 1;

    options.columns.forEach((col, colIdx) => {
      const val = rowObj[col.key];
      const cell = excelRow.getCell(colIdx + 1);
      cell.value = (val === undefined || val === null ? '' : val) as ExcelJS.CellValue;
      cell.font = { name: 'Calibri', size: 10, color: { argb: EXCEL_GREEN.textDark } };
      if (isEven) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.zebraFill } };
      }
      if (col.numFmt && typeof val === 'number' && Number.isFinite(val)) {
        cell.numFmt = col.numFmt;
      }
      cell.alignment = {
        vertical: 'middle',
        horizontal: col.align || (typeof val === 'number' ? 'right' : 'left'),
      };
      cell.border = {
        top: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
        bottom: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
        left: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
        right: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
      };

      const len = String(val ?? '').length + 2;
      if (len > maxLengths[colIdx]) maxLengths[colIdx] = len;
    });
  });

  // Apply column widths
  options.columns.forEach((col, idx) => {
    const computed = Math.min(46, Math.max(col.width || 11, maxLengths[idx] + 2));
    ws.getColumn(idx + 1).width = computed;
  });

  // AutoFilter on header row
  ws.autoFilter = {
    from: { row: 3, column: 1 },
    to: { row: 3, column: colCount },
  };

  const arrayBuffer = await wb.xlsx.writeBuffer();
  return Buffer.from(arrayBuffer);
}

export function normalizeHeaderKey(raw: unknown): string {
  return String(raw ?? '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

export function extractCellScalar(cellVal: ExcelJS.CellValue): unknown {
  if (cellVal === null || cellVal === undefined) return '';
  if (cellVal instanceof Date) return cellVal;
  if (typeof cellVal === 'object') {
    if ('result' in cellVal && cellVal.result !== undefined) return cellVal.result;
    if ('text' in cellVal && typeof cellVal.text === 'string') return cellVal.text;
    if ('richText' in cellVal && Array.isArray((cellVal as any).richText)) {
      return (cellVal as any).richText.map((rt: any) => rt.text || '').join('');
    }
    return String(cellVal);
  }
  return cellVal;
}

export async function parseExcelUpload(
  buffer: Buffer,
  expectedKeys: string[]
): Promise<{ headers: string[]; rows: Array<Record<string, unknown>> }> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer as any);
  const ws = wb.worksheets[0];
  if (!ws) return { headers: [], rows: [] };

  const expectedSet = new Set(expectedKeys.map(normalizeHeaderKey));
  let headerRowNumber = 1;
  let bestScore = -1;

  const scanLimit = Math.min(ws.rowCount, 12);
  for (let r = 1; r <= scanLimit; r++) {
    const row = ws.getRow(r);
    let score = 0;
    row.eachCell((cell) => {
      const k = normalizeHeaderKey(extractCellScalar(cell.value));
      if (k && expectedSet.has(k)) score++;
    });
    if (score > bestScore) {
      bestScore = score;
      headerRowNumber = r;
    }
  }

  const headerRow = ws.getRow(headerRowNumber);
  const colToKey = new Map<number, string>();
  const headers: string[] = [];
  headerRow.eachCell((cell, colNumber) => {
    const k = normalizeHeaderKey(extractCellScalar(cell.value));
    if (k) {
      colToKey.set(colNumber, k);
      headers.push(k);
    }
  });

  const rows: Array<Record<string, unknown>> = [];
  for (let r = headerRowNumber + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const obj: Record<string, unknown> = {};
    let hasValue = false;
    colToKey.forEach((key, colNumber) => {
      const val = extractCellScalar(row.getCell(colNumber).value);
      if (val !== '' && val !== null && val !== undefined) hasValue = true;
      obj[key] = val;
    });
    if (hasValue) rows.push(obj);
  }

  return { headers, rows };
}

export function parseNumericCell(val: unknown): number | null {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  let s = String(val).trim();
  if (!s || s === '-' || s === '—') return null;

  let negative = false;
  if (s.startsWith('(') && s.endsWith(')')) {
    negative = true;
    s = s.slice(1, -1).trim();
  } else if (s.startsWith('-')) {
    negative = true;
    s = s.slice(1).trim();
  }
  s = s.replace(/\s+/g, '');

  // Support Indonesian (1.250,50), US (1,250.50), comma decimal (12,5), and standard (1250.50)
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) {
    s = s.replace(/,/g, '');
  } else if (/^\d+,\d+$/.test(s)) {
    s = s.replace(',', '.');
  }

  const n = Number(s);
  if (!Number.isFinite(n)) return null;
  return negative ? -n : n;
}

// Deduplicated multi-item material parser used by both Admin & User Transaksi routes
export function parseMultiMaterialItems(body: Record<string, any>): Array<{ material_id: number; jumlah: number }> {
  const rawMat = body.material_id;
  const rawQty = body.jumlah;
  const mats = Array.isArray(rawMat) ? rawMat : rawMat !== undefined ? [rawMat] : [];
  const qtys = Array.isArray(rawQty) ? rawQty : rawQty !== undefined ? [rawQty] : [];
  const maxLen = Math.max(mats.length, qtys.length);
  const agg = new Map<number, number>();
  for (let i = 0; i < maxLen; i++) {
    const mid = Number(mats[i]);
    const qty = Number(qtys[i]);
    if (Number.isInteger(mid) && mid > 0 && Number.isFinite(qty) && qty > 0) {
      agg.set(mid, (agg.get(mid) || 0) + qty);
    }
  }
  return Array.from(agg.entries()).map(([material_id, jumlah]) => ({ material_id, jumlah }));
}

export interface StokReportColumnUser {
  label: string;
  username: string;
  sloc_kode: string;
}

export interface StokReportRowData {
  no: number;
  kode: string;
  nama: string;
  satuan: string;
  userVals: number[];
  total_gudang: number;
  main_camp: number;
  actual: number;
  realisasi: number;
  grand_total: number;
  sap_awal: number;
  sap_akhir: number;
  skpb_belum: number;
  asikie: number;
  dipinjam: number;
  pinjam: number;
  stok_in: number;
  selisih: number;
  keterangan: string;
}

export async function buildStokPersediaanWorkbookBuffer(options: {
  tahun: number;
  userColumns: StokReportColumnUser[];
  rows: StokReportRowData[];
  totals: {
    userVals: number[];
    total_gudang: number;
    main_camp: number;
    actual: number;
    realisasi: number;
    grand_total: number;
    sap_awal: number;
    sap_akhir: number;
    skpb_belum: number;
    asikie: number;
    dipinjam: number;
    pinjam: number;
    stok_in: number;
    selisih: number;
  };
}): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'WebGudang';
  wb.created = new Date();

  const uCount = options.userColumns.length;
  const ws = wb.addWorksheet(`Stok ${options.tahun}`, {
    views: [{ state: 'frozen', xSplit: 4, ySplit: 2 }],
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      paperSize: 9,
    },
  });

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
    bottom: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
    left: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
    right: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
  };
  const headerBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
    bottom: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
    left: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
    right: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
  };
  const headerFill: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.headerFill } };
  const acctFmt = '#,##0.00;(#,##0.00);"-"';

  // Column indices (1-based) — completely omits STOK GUDANG SLOC columns if uCount === 0
  const cNo = 1;
  const cKode = 2;
  const cNama = 3;
  const cStn = 4;
  const cUserStart = 5;
  const cUserEnd = cUserStart + uCount - 1;
  const cTotal = uCount > 0 ? cUserEnd + 1 : 5;
  const cMainCamp = cTotal + 1;
  const cActual = cMainCamp + 1;
  const cReal = cActual + 1;
  const cGrand = cReal + 1;
  const cSapAwal = cGrand + 1;
  const cSapAkhir = cSapAwal + 1;
  const cSkpb = cSapAkhir + 1;
  const cAsikie = cSkpb + 1;
  const cDipinjam = cAsikie + 1;
  const cPinjam = cDipinjam + 1;
  const cStokIn = cPinjam + 1;
  const cSelisih = cStokIn + 1;
  const cKet = cSelisih + 1;

  ws.getRow(1).height = 24;
  ws.getRow(2).height = 22;

  // Rowspan-2 headers
  const singleHeaders: Array<[number, string]> = [
    [cNo, 'No'],
    [cKode, 'KODE'],
    [cNama, 'NAMA BAHAN'],
    [cStn, 'STN'],
    [cTotal, 'TOTAL'],
    [cMainCamp, 'MAIN CAMP'],
    [cActual, 'ACTUAL'],
    [cReal, 'REALISASI'],
    [cGrand, 'GRAND TOTAL'],
    [cKet, 'KETERANGAN'],
  ];
  for (const [col, label] of singleHeaders) {
    ws.mergeCells(1, col, 2, col);
    ws.getCell(1, col).value = label;
  }

  // Grouped headers
  if (uCount > 0) {
    if (uCount > 1) ws.mergeCells(1, cUserStart, 1, cUserEnd);
    ws.getCell(1, cUserStart).value = 'STOK GUDANG';
    options.userColumns.forEach((u, i) => {
      ws.getCell(2, cUserStart + i).value = u.label;
    });
  }

  ws.mergeCells(1, cSapAwal, 1, cSapAkhir);
  ws.getCell(1, cSapAwal).value = 'STOK SAP';
  ws.getCell(2, cSapAwal).value = 'AWAL';
  ws.getCell(2, cSapAkhir).value = 'STOK AKHIR';

  ws.mergeCells(1, cSkpb, 1, cSelisih);
  ws.getCell(1, cSkpb).value = 'SELISIH STOK FISIK';
  ws.getCell(2, cSkpb).value = 'SKPB BELUM';
  ws.getCell(2, cAsikie).value = 'ASIKIE';
  ws.getCell(2, cDipinjam).value = 'DI PINJAM';
  ws.getCell(2, cPinjam).value = 'PINJAM';
  ws.getCell(2, cStokIn).value = 'STOK IN';
  ws.getCell(2, cSelisih).value = '(+/-)';

  for (let r = 1; r <= 2; r++) {
    for (let c = 1; c <= cKet; c++) {
      const cell = ws.getCell(r, c);
      cell.fill = headerFill;
      cell.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: EXCEL_GREEN.textWhite } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = headerBorder;
    }
  }

  // Data rows
  options.rows.forEach((row, idx) => {
    const rNum = 3 + idx;
    const xRow = ws.getRow(rNum);
    xRow.height = 19;
    const isEven = idx % 2 === 1;

    const vals: Array<[number, ExcelJS.CellValue, boolean]> = [
      [cNo, row.no, false],
      [cKode, row.kode, false],
      [cNama, row.nama, false],
      [cStn, row.satuan, false],
    ];
    if (uCount > 0) {
      row.userVals.forEach((v, i) => vals.push([cUserStart + i, v, true]));
    }
    vals.push(
      [cTotal, row.total_gudang, true],
      [cMainCamp, row.main_camp, true],
      [cActual, row.actual, true],
      [cReal, row.realisasi, true],
      [cGrand, row.grand_total, true],
      [cSapAwal, row.sap_awal, true],
      [cSapAkhir, row.sap_akhir, true],
      [cSkpb, row.skpb_belum, true],
      [cAsikie, row.asikie, true],
      [cDipinjam, row.dipinjam, true],
      [cPinjam, row.pinjam, true],
      [cStokIn, row.stok_in, true],
      [cSelisih, row.selisih, true],
      [cKet, row.keterangan || '', false]
    );

    for (const [col, val, isNum] of vals) {
      const cell = xRow.getCell(col);
      cell.value = val;
      cell.border = thinBorder;
      if (isEven) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.zebraFill } };
      }
      cell.font = {
        name: 'Calibri',
        size: 9.5,
        color: col === cSelisih && typeof val === 'number' && val < -0.0005 ? { argb: EXCEL_GREEN.pctLowRed } : { argb: EXCEL_GREEN.textDark },
        bold: col === cSelisih && typeof val === 'number' && val < -0.0005,
      };
      if (isNum) {
        cell.numFmt = acctFmt;
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
      } else {
        cell.alignment = { vertical: 'middle', horizontal: col === cNo || col === cStn ? 'center' : 'left' };
      }
    }
  });

  // Bottom TOTAL row (Consistent Green Total Band)
  const totRowNum = 3 + options.rows.length;
  const totRow = ws.getRow(totRowNum);
  totRow.height = 22;
  ws.mergeCells(totRowNum, cNo, totRowNum, cStn);
  totRow.getCell(cNo).value = 'TOTAL';
  const totPairs: Array<[number, number]> = [];
  if (uCount > 0) {
    options.totals.userVals.forEach((v, i) => totPairs.push([cUserStart + i, v]));
  }
  totPairs.push(
    [cTotal, options.totals.total_gudang],
    [cMainCamp, options.totals.main_camp],
    [cActual, options.totals.actual],
    [cReal, options.totals.realisasi],
    [cGrand, options.totals.grand_total],
    [cSapAwal, options.totals.sap_awal],
    [cSapAkhir, options.totals.sap_akhir],
    [cSkpb, options.totals.skpb_belum],
    [cAsikie, options.totals.asikie],
    [cDipinjam, options.totals.dipinjam],
    [cPinjam, options.totals.pinjam],
    [cStokIn, options.totals.stok_in],
    [cSelisih, options.totals.selisih]
  );
  for (const [col, val] of totPairs) {
    const cell = totRow.getCell(col);
    cell.value = val;
    cell.numFmt = acctFmt;
  }
  totRow.getCell(cKet).value = '';
  for (let c = 1; c <= cKet; c++) {
    const cell = totRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.totalFill } };
    cell.border = {
      top: { style: 'medium', color: { argb: EXCEL_GREEN.headerBorder } },
      bottom: { style: 'medium', color: { argb: EXCEL_GREEN.headerBorder } },
      left: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
      right: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
    };
    const isNegSel = c === cSelisih && options.totals.selisih < -0.0005;
    cell.font = { name: 'Calibri', size: 9.5, bold: true, color: isNegSel ? { argb: EXCEL_GREEN.pctLowRed } : { argb: EXCEL_GREEN.textDark } };
    cell.alignment = { vertical: 'middle', horizontal: c <= cStn ? 'center' : c < cKet ? 'right' : 'left' };
  }

  // Column widths
  ws.getColumn(cNo).width = 5;
  ws.getColumn(cKode).width = 16;
  ws.getColumn(cNama).width = 28;
  ws.getColumn(cStn).width = 6;
  if (uCount > 0) {
    for (let c = cUserStart; c <= cUserEnd; c++) ws.getColumn(c).width = 9.5;
  }
  for (let c = cTotal; c <= cSelisih; c++) ws.getColumn(c).width = 12;
  ws.getColumn(cKet).width = 22;

  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

export interface TrackingMatrixExportItem {
  rencana_nama: string;
  material_label: string;
  satuan: string;
  rktMonths: number[];
  accRkt: number[];
  realMonths: number[];
  accReal: number[];
  selisih: number[];
  accSelisih: number[];
  pctMonths: Array<number | null>;
  rktTotal: number;
  realTotal: number;
  totalAccSelisih: number;
  totalPct: number | null;
}

/**
 * Export ALL tracked Rencana Kerja into one clean stacked 7-row Green-Header Tracking Matrix workbook.
 * Also fully compatible with round-trip Import RKT!
 */
export async function buildTrackingMatrixWorkbookBuffer(options: {
  tahun: number;
  trackingPeriod: string;
  months: string[];
  items: TrackingMatrixExportItem[];
}): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'WebGudang';
  wb.created = new Date();

  const ws = wb.addWorksheet(`Tracking ${options.tahun}`, {
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      paperSize: 9,
    },
  });

  const colCount = 14; // Col 1: Plan Name / Metric, Col 2..13: Jan..Dec, Col 14: Total
  const todayFormatted = fmtDateOnly(new Date().toISOString().slice(0, 10));

  // Row 1: Title Banner
  ws.mergeCells(1, 1, 1, colCount);
  const tCell = ws.getCell(1, 1);
  tCell.value = `TRACKING AKTIVITAS RENCANA KERJA — TAHUN ${options.tahun}`;
  tCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: EXCEL_GREEN.textWhite } };
  tCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.titleFill } };
  tCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 28;

  // Row 2: Subtitle
  ws.mergeCells(2, 1, 2, colCount);
  const sCell = ws.getCell(2, 1);
  sCell.value = `Diekspor pada ${todayFormatted} · Periode cutoff: ${options.trackingPeriod} · Total ${options.items.length} rencana kerja · Edit angka baris RKT lalu impor kembali untuk memperbarui target RKT.`;
  sCell.font = { name: 'Calibri', size: 9.5, italic: true, color: { argb: EXCEL_GREEN.subtitleText } };
  sCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.subtitleFill } };
  sCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(2).height = 20;

  const gridBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
    bottom: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
    left: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
    right: { style: 'thin', color: { argb: EXCEL_GREEN.gridBorder } },
  };
  const numDashFmt = '#,##0.##;- #,##0.##;"-"';
  const numZeroFmt = '#,##0.##;- #,##0.##;0';
  const pctFmt = '0.0"%"';

  let curRow = 4;

  for (const item of options.items) {
    // Block Header Row: [Rencana Kerja Name] | Jan..Dec | Total
    const hRow = ws.getRow(curRow);
    hRow.height = 23;
    const headers = [item.rencana_nama, ...options.months, 'Total'];
    headers.forEach((lbl, idx) => {
      const cell = hRow.getCell(idx + 1);
      cell.value = lbl;
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: EXCEL_GREEN.textWhite } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.headerFill } };
      cell.alignment = { vertical: 'middle', horizontal: idx === 0 ? 'left' : 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
        bottom: { style: 'medium', color: { argb: EXCEL_GREEN.headerBorder } },
        left: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
        right: { style: 'thin', color: { argb: EXCEL_GREEN.headerBorder } },
      };
    });
    curRow++;

    const writeNumericRow = (
      label: string,
      vals: number[],
      totalVal: number | null,
      opts: { isAcc?: boolean; isBold?: boolean; zeroAsDash?: boolean }
    ) => {
      const r = ws.getRow(curRow);
      r.height = 19;
      const lblCell = r.getCell(1);
      lblCell.value = label;
      lblCell.font = { name: 'Calibri', size: 10, bold: Boolean(opts.isBold), color: { argb: EXCEL_GREEN.textDark } };
      lblCell.alignment = { vertical: 'middle', horizontal: 'left' };
      lblCell.border = gridBorder;
      if (opts.isAcc) {
        lblCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.subtitleFill } };
      }

      for (let i = 0; i < 12; i++) {
        const c = r.getCell(2 + i);
        c.value = Number(vals[i] || 0);
        c.numFmt = opts.zeroAsDash ? numDashFmt : numZeroFmt;
        c.font = { name: 'Calibri', size: 10, bold: Boolean(opts.isBold), color: { argb: EXCEL_GREEN.textDark } };
        c.alignment = { vertical: 'middle', horizontal: 'right' };
        c.border = gridBorder;
        if (opts.isAcc) {
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.subtitleFill } };
        }
      }

      const tc = r.getCell(14);
      if (totalVal !== null) {
        tc.value = Number(totalVal || 0);
        tc.numFmt = opts.zeroAsDash ? numDashFmt : numZeroFmt;
      } else {
        tc.value = '';
      }
      tc.font = { name: 'Calibri', size: 10, bold: Boolean(opts.isBold), color: { argb: EXCEL_GREEN.textDark } };
      tc.alignment = { vertical: 'middle', horizontal: 'right' };
      tc.border = gridBorder;
      if (opts.isAcc) {
        tc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.subtitleFill } };
      }
      curRow++;
    };

    writeNumericRow('RKT', item.rktMonths, item.rktTotal, { isBold: true, zeroAsDash: true });
    writeNumericRow('Acc. RKT', item.accRkt, item.rktTotal, { isAcc: true, zeroAsDash: true });
    writeNumericRow('Riil', item.realMonths, item.realTotal, { zeroAsDash: true });
    writeNumericRow('Acc. Riil', item.accReal, item.realTotal, { isAcc: true, zeroAsDash: true });
    writeNumericRow('Selisih', item.selisih, null, { zeroAsDash: true });
    writeNumericRow('Acc. Selisih', item.accSelisih, item.totalAccSelisih, { isAcc: true, zeroAsDash: false });

    // Row 7: %
    const pRow = ws.getRow(curRow);
    pRow.height = 20;
    const pLbl = pRow.getCell(1);
    pLbl.value = '%';
    pLbl.font = { name: 'Calibri', size: 10, bold: true, color: { argb: EXCEL_GREEN.textDark } };
    pLbl.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.pctGrayFill } };
    pLbl.alignment = { vertical: 'middle', horizontal: 'left' };
    pLbl.border = { ...gridBorder, bottom: { style: 'medium', color: { argb: EXCEL_GREEN.headerFill } } };

    const pctSeries: Array<number | null> = [...item.pctMonths, item.totalPct];
    pctSeries.forEach((pct, idx) => {
      const c = pRow.getCell(2 + idx);
      c.alignment = { vertical: 'middle', horizontal: 'right' };
      c.border = { ...gridBorder, bottom: { style: 'medium', color: { argb: EXCEL_GREEN.headerFill } } };
      if (pct === null) {
        c.value = 0;
        c.numFmt = pctFmt;
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: EXCEL_GREEN.pctGrayFill } };
        c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: EXCEL_GREEN.textDark } };
      } else {
        c.value = Number(pct.toFixed(1));
        c.numFmt = pctFmt;
        c.font = {
          name: 'Calibri',
          size: 10,
          bold: true,
          color: { argb: pct >= 90 ? EXCEL_GREEN.pctOkBlue : EXCEL_GREEN.pctLowRed },
        };
      }
    });

    curRow += 2; // 1 blank spacer row before next Rencana Kerja block
  }

  // Column widths
  ws.getColumn(1).width = 22;
  for (let c = 2; c <= 13; c++) ws.getColumn(c).width = 11.5;
  ws.getColumn(14).width = 13.5;

  const arr = await wb.xlsx.writeBuffer();
  return Buffer.from(arr);
}

/**
 * Parse SAP Stock export (.xlsx or .csv/.tsv) from the first worksheet (halaman awal)
 * and ACCUMULATE stock quantities for every duplicate Material Code into SAP AWAL.
 * Supports both single-row SAP MB52/MMBE exports and 2-row merged headers (e.g. Row 1: KODE / STOK SAP, Row 2: AWAL / STOK AKHIR).
 */
export async function parseSapStockUpload(
  buffer: Buffer,
  filename: string
): Promise<{ totalsByKode: Map<string, number>; matchedRows: number }> {
  const codeAliases = [
    'kode', 'kode_material', 'code_material', 'material', 'material_code', 'material_number',
    'mat_no', 'matnr', 'kode_bahan', 'no_material', 'part_no',
  ];
  const qtyPriorityGroups = [
    ['stok_sap_awal', 'sap_awal', 'awal', 'stok_awal'],
    ['stok_sap', 'unrestricted', 'valuated_unrestricted_use_stock', 'unrestricted_use', 'unrestricted_stock', 'labst'],
    ['stok_sap_stok_akhir', 'stok_akhir', 'stock', 'stok', 'qty', 'quantity', 'saldo', 'jumlah'],
    ['total'],
  ];
  const allQtyAliases = qtyPriorityGroups.flat();

  const totalsByKode = new Map<string, number>();
  let matchedRows = 0;

  const ext = (filename || '').toLowerCase();

  if (ext.endsWith('.csv') || ext.endsWith('.txt') || ext.endsWith('.tsv')) {
    const text = buffer.toString('utf8').replace(/^\uFEFF/, '');
    const lines = text.split(/\r?\n/).filter((l) => l.trim().length > 0);
    if (lines.length >= 2) {
      const first = lines[0];
      const sep = first.includes('\t') ? '\t' : first.includes(';') ? ';' : ',';
      let headerIdx = 0;
      let bestScore = -1;
      const allAliases = new Set([...codeAliases, ...allQtyAliases]);
      for (let i = 0; i < Math.min(lines.length, 10); i++) {
        const cols = lines[i].split(sep).map((c) => normalizeHeaderKey(c.replace(/^"|"$/g, '')));
        const score = cols.filter((k) => allAliases.has(k)).length;
        if (score > bestScore) {
          bestScore = score;
          headerIdx = i;
        }
      }
      const headers = lines[headerIdx].split(sep).map((c) => normalizeHeaderKey(c.replace(/^"|"$/g, '')));
      let codeCol = headers.findIndex((h) => codeAliases.includes(h));
      if (codeCol < 0) {
        codeCol = headers.findIndex((h) => (h.includes('kode') || h.includes('material')) && !h.includes('nama') && !h.includes('desc'));
      }
      let qtyCol = -1;
      for (const group of qtyPriorityGroups) {
        qtyCol = headers.findIndex((h) => group.includes(h));
        if (qtyCol >= 0) break;
      }
      if (qtyCol < 0) {
        qtyCol = headers.findIndex((h) => h.includes('awal') || h.includes('unrestricted') || h.includes('stok') || h.includes('qty'));
      }

      if (codeCol >= 0 && qtyCol >= 0) {
        for (let i = headerIdx + 1; i < lines.length; i++) {
          const parts = lines[i].split(sep).map((c) => c.trim().replace(/^"|"$/g, ''));
          const code = String(parts[codeCol] ?? '').trim().toUpperCase();
          if (!code || code === 'TOTAL' || code === 'GRAND TOTAL' || code === 'SUBTOTAL') continue;
          const qty = parseNumericCell(parts[qtyCol]);
          if (qty === null) continue;
          totalsByKode.set(code, (totalsByKode.get(code) || 0) + qty);
          matchedRows++;
        }
      }
    }
    return { totalsByKode, matchedRows };
  }

  // Excel (.xlsx): read FIRST worksheet (halaman awal) with 1-row & 2-row merged header support
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer as any);
  const ws = wb.worksheets[0];
  if (!ws) return { totalsByKode, matchedRows };

  const scanLimit = Math.min(ws.rowCount, 15);
  const maxCols = Math.max(ws.columnCount, 30);

  // Build normalized text grid for top header scan rows
  const grid: string[][] = [];
  for (let r = 1; r <= scanLimit; r++) {
    const row = ws.getRow(r);
    const arr: string[] = [''];
    for (let c = 1; c <= maxCols; c++) {
      arr.push(normalizeHeaderKey(extractCellScalar(row.getCell(c).value)));
    }
    grid[r] = arr;
  }

  // Detect best header row or 2-row header pair (e.g. Row 1: KODE / STOK SAP, Row 2: AWAL / STOK AKHIR)
  const codeSet = new Set(codeAliases);
  const qtySet = new Set(allQtyAliases);

  let bestCodeCol = -1;
  let bestQtyCol = -1;
  let bestQtyPriority = 999;
  let dataStartRow = 2;

  for (let r = 1; r <= scanLimit; r++) {
    // Evaluate single row r AND stacked pair (r, r+1)
    const variants: Array<{ endRow: number; singleKeys: string[]; combinedKeys: string[] }> = [];
    const rKeys = grid[r] || [];
    variants.push({ endRow: r, singleKeys: rKeys, combinedKeys: rKeys });

    if (r + 1 <= scanLimit) {
      const r2Keys = grid[r + 1] || [];
      const single: string[] = [''];
      const combined: string[] = [''];
      for (let c = 1; c <= maxCols; c++) {
        const k1 = rKeys[c] || '';
        const k2 = r2Keys[c] || '';
        single.push(k2 || k1);
        if (k1 && k2 && k1 !== k2) {
          combined.push(`${k1}_${k2}`);
        } else {
          combined.push(k2 || k1);
        }
      }
      variants.push({ endRow: r + 1, singleKeys: single, combinedKeys: combined });
    }

    for (const v of variants) {
      // Find code column
      let cCol = -1;
      for (let c = 1; c <= maxCols; c++) {
        if (codeSet.has(v.singleKeys[c]) || codeSet.has(v.combinedKeys[c])) {
          cCol = c;
          break;
        }
      }
      if (cCol < 0) {
        for (let c = 1; c <= maxCols; c++) {
          const k = v.singleKeys[c] || '';
          if ((k.includes('kode') || k.includes('material')) && !k.includes('nama') && !k.includes('desc') && !k.includes('text')) {
            cCol = c;
            break;
          }
        }
      }
      if (cCol < 0) continue;

      // Find best priority qty column
      let qCol = -1;
      let qPrio = 999;
      for (let p = 0; p < qtyPriorityGroups.length; p++) {
        const grp = qtyPriorityGroups[p];
        for (let c = 1; c <= maxCols; c++) {
          if (c === cCol) continue;
          if (grp.includes(v.combinedKeys[c]) || grp.includes(v.singleKeys[c])) {
            qCol = c;
            qPrio = p;
            break;
          }
        }
        if (qCol >= 0) break;
      }
      if (qCol < 0) {
        for (let c = 1; c <= maxCols; c++) {
          if (c === cCol) continue;
          const k = v.combinedKeys[c] || v.singleKeys[c] || '';
          if (k.includes('awal') || k.includes('unrestricted') || k.includes('stok') || k.includes('qty') || k.includes('saldo')) {
            qCol = c;
            qPrio = 50;
            break;
          }
        }
      }
      if (qCol < 0) continue;

      // Prefer strictly better qty priority (e.g., stok_sap_awal / awal over total / stok_sap)
      if (qPrio < bestQtyPriority || (qPrio === bestQtyPriority && bestCodeCol < 0)) {
        bestCodeCol = cCol;
        bestQtyCol = qCol;
        bestQtyPriority = qPrio;
        dataStartRow = v.endRow + 1;
      }
    }
  }

  // Fallback: if headers were unusual, check if sheet has typical B=KODE, T=AWAL layout with code-like values
  if (bestCodeCol < 0 || bestQtyCol < 0) {
    // Try standard single-row parse fallback
    const parsed = await parseExcelUpload(buffer, [...codeAliases, ...allQtyAliases]);
    for (const row of parsed.rows) {
      let code = '';
      for (const k of codeAliases) {
        if (row[k] !== undefined && row[k] !== null && String(row[k]).trim() !== '') {
          code = String(row[k]).trim().toUpperCase();
          break;
        }
      }
      if (!code || code === 'TOTAL' || code === 'GRAND TOTAL') continue;
      let qty: number | null = null;
      for (const k of allQtyAliases) {
        if (k in row) {
          const p = parseNumericCell(row[k]);
          if (p !== null) { qty = p; break; }
        }
      }
      if (qty === null) continue;
      totalsByKode.set(code, (totalsByKode.get(code) || 0) + qty);
      matchedRows++;
    }
    return { totalsByKode, matchedRows };
  }

  // Scan ALL rows on worksheet 1 starting at dataStartRow and ACCUMULATE by material code
  for (let r = dataStartRow; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const firstColText = String(extractCellScalar(row.getCell(1).value) ?? '').trim().toUpperCase();
    const code = String(extractCellScalar(row.getCell(bestCodeCol).value) ?? '').trim().toUpperCase();

    // Skip footer TOTAL rows or repeated header rows
    if (!code || code === 'TOTAL' || code === 'GRAND TOTAL' || code === 'SUBTOTAL' || codeSet.has(normalizeHeaderKey(code))) {
      continue;
    }
    if (firstColText === 'TOTAL' || firstColText === 'GRAND TOTAL' || firstColText === 'SUBTOTAL') {
      continue;
    }

    const rawQty = extractCellScalar(row.getCell(bestQtyCol).value);
    const qty = parseNumericCell(rawQty);
    if (qty === null) continue;

    totalsByKode.set(code, (totalsByKode.get(code) || 0) + qty);
    matchedRows++;
  }

  return { totalsByKode, matchedRows };
}

/**
 * Parse Tracking RKT Excel upload — supports BOTH:
 * 1) Stacked 7-row Tracking Matrix export ([Plan Name] | Jan..Dec | Total, followed by RKT row)
 * 2) Flat table format (Nama_Rencana_Kerja | Metrik | Jan..Dec)
 */
export async function parseTrackingRktUpload(
  buffer: Buffer
): Promise<Array<{ planName: string; months: Array<number | null> }>> {
  const monthKeysEn = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const monthKeysId = ['jan', 'feb', 'mar', 'apr', 'mei', 'jun', 'jul', 'agu', 'sep', 'okt', 'nov', 'des'];

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer as any);
  const ws = wb.worksheets[0];
  if (!ws) return [];

  const results: Array<{ planName: string; months: Array<number | null> }> = [];

  // Pass 1: Detect stacked matrix blocks (header row with col2..13 matching Jan..Dec)
  let currentPlanName = '';
  let monthCols: number[] = [];

  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const col1 = String(extractCellScalar(row.getCell(1).value) ?? '').trim();
    const col1Norm = normalizeHeaderKey(col1);

    // Check if this row is a month-header row (at least 10 of 12 months match across columns)
    const detectedCols: number[] = Array(12).fill(-1);
    let matchedMonths = 0;
    const maxC = Math.max(ws.columnCount, 16);
    for (let c = 2; c <= maxC; c++) {
      const k = normalizeHeaderKey(extractCellScalar(row.getCell(c).value));
      for (let m = 0; m < 12; m++) {
        if (k === monthKeysEn[m] || k === monthKeysId[m]) {
          if (detectedCols[m] < 0) {
            detectedCols[m] = c;
            matchedMonths++;
          }
          break;
        }
      }
    }

    if (matchedMonths >= 10) {
      // Distinguish flat header (Nama_Rencana_Kerja | Metrik | Jan..Dec) vs stacked block header ([PlanName] | Jan..Dec)
      if (col1Norm === 'nama_rencana_kerja' || col1Norm === 'rencana_kerja' || col1Norm === 'pupuk') {
        // Flat format detected — fall back to Pass 2
        currentPlanName = '';
        monthCols = [];
        break;
      }
      currentPlanName = col1;
      monthCols = detectedCols;
      continue;
    }

    if (currentPlanName && monthCols.length === 12 && col1Norm === 'rkt') {
      const months: Array<number | null> = monthCols.map((cIdx) =>
        cIdx > 0 ? parseNumericCell(extractCellScalar(row.getCell(cIdx).value)) : null
      );
      results.push({ planName: currentPlanName, months });
      currentPlanName = '';
    }
  }

  if (results.length > 0) return results;

  // Pass 2: Fallback to legacy flat table format
  const { rows } = await parseExcelUpload(buffer, ['nama_rencana_kerja', 'metrik', ...monthKeysEn, ...monthKeysId]);
  for (const row of rows) {
    const metrik = String(row.metrik ?? 'RKT').trim().toUpperCase();
    if (metrik && metrik !== 'RKT') continue;
    const planName = String(row.nama_rencana_kerja ?? row.rencana_kerja ?? '').trim();
    if (!planName) continue;
    const months: Array<number | null> = [];
    for (let i = 0; i < 12; i++) {
      months.push(parseNumericCell(row[monthKeysEn[i]] ?? row[monthKeysId[i]] ?? row[`m_${i + 1}`]));
    }
    results.push({ planName, months });
  }
  return results;
}

