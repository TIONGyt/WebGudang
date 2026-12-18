import ExcelJS from 'exceljs';
import { fmtDateOnly } from './db.ts';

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

  // Row 1: Title Banner
  ws.mergeCells(1, 1, 1, colCount);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = options.title;
  titleCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 28;

  // Row 2: Subtitle / Export Stamp / Template note
  ws.mergeCells(2, 1, 2, colCount);
  const subCell = ws.getCell(2, 1);
  const todayFormatted = fmtDateOnly(new Date().toISOString().slice(0, 10));
  subCell.value =
    options.subtitle ||
    `Diekspor pada ${todayFormatted} · File ini juga dapat digunakan langsung sebagai template import (jangan ubah judul kolom di baris 3).`;
  subCell.font = { name: 'Calibri', size: 9.5, italic: true, color: { argb: 'FF334155' } };
  subCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  subCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(2).height = 20;

  // Row 3: Column Headers
  const headerRow = ws.getRow(3);
  headerRow.height = 24;
  options.columns.forEach((col, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = col.header;
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A5F' } };
    cell.alignment = {
      vertical: 'middle',
      horizontal: col.align === 'right' ? 'right' : col.align === 'center' ? 'center' : 'left',
      wrapText: true,
    };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF1E293B' } },
      bottom: { style: 'medium', color: { argb: 'FF0F172A' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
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
      cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      if (isEven) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      }
      if (col.numFmt && typeof val === 'number' && Number.isFinite(val)) {
        cell.numFmt = col.numFmt;
      }
      cell.alignment = {
        vertical: 'middle',
        horizontal: col.align || (typeof val === 'number' ? 'right' : 'left'),
      };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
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

function extractCellScalar(cellVal: ExcelJS.CellValue): unknown {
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
  if (!s) return null;
  // Support Indonesian formatted numbers like 1.250,50 or standard 1250.50
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^\d+,\d+$/.test(s)) {
    s = s.replace(',', '.');
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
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
