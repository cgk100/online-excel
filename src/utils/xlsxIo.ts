import * as XLSX from 'xlsx';
import type { CellData, ColumnSchema, SheetData, WorkbookData } from '../types/spreadsheet';
import {
  createEvalContext,
  evaluateCell,
  formatDisplayValue,
  resolveEffectiveDecimals,
  resolveEffectiveFormat,
  cellKey,
  colIndexToLetter,
  shiftFormulaReferences,
} from '../engine/formula';
import { DEFAULT_COL_COUNT, DEFAULT_ROW_COUNT } from '../engine/seed';

export function exportWorkbookToXlsx(workbook: WorkbookData) {
  const wb = XLSX.utils.book_new();
  const ctx = createEvalContext(workbook);

  for (const sheet of workbook.sheets) {
    let maxRow = 0;
    let maxCol = 0;
    for (const k of Object.keys(sheet.cells)) {
      const [rStr, cStr] = k.split(',');
      const r = Number(rStr);
      const c = Number(cStr);
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    }
    for (const cStr of Object.keys(sheet.colTypes || {})) {
      const c = Number(cStr);
      if (sheet.colTypes?.[c]?.title && c > maxCol) maxCol = c;
    }

    const hasHeaderTitles = Object.values(sheet.colTypes || {}).some((s) => Boolean(s?.title?.trim()));
    const rowOffset = hasHeaderTitles ? 1 : 0;

    const aoa: (string | number | boolean | null)[][] = [];
    if (hasHeaderTitles) {
      const headerRow: string[] = [];
      for (let c = 0; c <= maxCol; c++) {
        headerRow.push(sheet.colTypes?.[c]?.title?.trim() || colIndexToLetter(c));
      }
      aoa.push(headerRow);
    }

    for (let r = 0; r <= maxRow; r++) {
      const rowArr: (string | number | boolean | null)[] = [];
      for (let c = 0; c <= maxCol; c++) {
        const cell = sheet.cells[cellKey(r, c)];
        if (!cell) {
          rowArr.push(null);
        } else {
          const val = evaluateCell(ctx, sheet.id, r, c);
          rowArr.push(val);
        }
      }
      aoa.push(rowArr);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);

    // Attach formulas so Excel also preserves formula strings
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (cell.raw.startsWith('=')) {
        const [rStr, cStr] = k.split(',');
        const r = Number(rStr);
        const c = Number(cStr);
        const addr = XLSX.utils.encode_cell({ r: r + rowOffset, c });
        const val = evaluateCell(ctx, sheet.id, r, c);
        const exportedFormula =
          rowOffset > 0 ? shiftFormulaReferences(cell.raw, rowOffset, 0) : cell.raw;
        ws[addr] = {
          t: typeof val === 'number' ? 'n' : typeof val === 'boolean' ? 'b' : 's',
          v: val ?? '',
          f: exportedFormula.slice(1),
        };
      }
    }

    XLSX.utils.book_append_sheet(wb, ws, sheet.name.slice(0, 31));
  }

  XLSX.writeFile(wb, `${workbook.title || '协同表格'}.xlsx`);
}

export function exportSheetToCsv(workbook: WorkbookData, sheetId: string) {
  const sheet = workbook.sheets.find((s) => s.id === sheetId);
  if (!sheet) return;
  const ctx = createEvalContext(workbook);

  let maxRow = 0;
  let maxCol = 0;
  for (const k of Object.keys(sheet.cells)) {
    const [rStr, cStr] = k.split(',');
    maxRow = Math.max(maxRow, Number(rStr));
    maxCol = Math.max(maxCol, Number(cStr));
  }
  for (const cStr of Object.keys(sheet.colTypes || {})) {
    const c = Number(cStr);
    if (sheet.colTypes?.[c]?.title && c > maxCol) maxCol = c;
  }

  const escapeCsv = (text: string) => {
    if (text.includes(',') || text.includes('"') || text.includes('\n')) {
      return `"${text.replace(/"/g, '""')}"`;
    }
    return text;
  };

  const lines: string[] = [];
  const hasHeaderTitles = Object.values(sheet.colTypes || {}).some((s) => Boolean(s?.title?.trim()));
  if (hasHeaderTitles) {
    const headerCols: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      headerCols.push(escapeCsv(sheet.colTypes?.[c]?.title?.trim() || colIndexToLetter(c)));
    }
    lines.push(headerCols.join(','));
  }

  for (let r = 0; r <= maxRow; r++) {
    const cols: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const cell = sheet.cells[cellKey(r, c)];
      const colSchema = sheet.colTypes?.[c];
      const effFormat = resolveEffectiveFormat(cell?.style?.numberFormat, colSchema);
      const effDecimals = resolveEffectiveDecimals(cell?.style, colSchema, effFormat);
      const val = cell ? evaluateCell(ctx, sheet.id, r, c) : null;
      const text = cell ? formatDisplayValue(val, effFormat, effDecimals) : '';
      cols.push(escapeCsv(text));
    }
    lines.push(cols.join(','));
  }

  const blob = new Blob(['\uFEFF' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${workbook.title}-${sheet.name}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export async function importFileToSheet(file: File): Promise<SheetData> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const firstSheetName = wb.SheetNames[0];
  const ws = wb.Sheets[firstSheetName];
  const ref = ws['!ref'];
  const cells: Record<string, CellData> = {};
  const colTypes: Record<number, ColumnSchema> = {};

  let maxRow = DEFAULT_ROW_COUNT;
  let maxCol = DEFAULT_COL_COUNT;

  if (ref) {
    const range = XLSX.utils.decode_range(ref);
    maxRow = Math.max(DEFAULT_ROW_COUNT, range.e.r + 10);
    maxCol = Math.max(DEFAULT_COL_COUNT, range.e.c + 5);

    // Detect whether the first row is a pure text header row; if so, promote it into column headers
    let firstRowLooksLikeHeader = range.e.r > range.s.r;
    if (firstRowLooksLikeHeader) {
      let nonEmptyHeaders = 0;
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r: range.s.r, c });
        const cellObj = ws[addr];
        if (!cellObj || cellObj.v === undefined || cellObj.v === null || String(cellObj.v).trim() === '') {
          continue;
        }
        if (cellObj.f || typeof cellObj.v === 'number' || typeof cellObj.v === 'boolean') {
          firstRowLooksLikeHeader = false;
          break;
        }
        nonEmptyHeaders++;
      }
      if (nonEmptyHeaders === 0) firstRowLooksLikeHeader = false;
    }

    const startDataRow = firstRowLooksLikeHeader ? range.s.r + 1 : range.s.r;
    if (firstRowLooksLikeHeader) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r: range.s.r, c });
        const cellObj = ws[addr];
        const title = cellObj?.v !== undefined && cellObj?.v !== null ? String(cellObj.v).trim() : '';
        if (title) {
          colTypes[c] = { type: 'general', title };
        }
      }
    }

    for (let r = startDataRow; r <= range.e.r; r++) {
      const targetRow = firstRowLooksLikeHeader ? r - 1 : r;
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cellObj = ws[addr];
        if (!cellObj) continue;
        let raw = cellObj.f
          ? `=${cellObj.f}`
          : cellObj.v !== undefined && cellObj.v !== null
          ? String(cellObj.v)
          : '';
        if (raw !== '') {
          if (firstRowLooksLikeHeader && raw.startsWith('=')) {
            raw = shiftFormulaReferences(raw, -1, 0);
          }
          cells[cellKey(targetRow, c)] = {
            raw,
            style: { borderAll: true },
          };
        }
      }
    }
  }

  return {
    id: `sheet-${Date.now().toString(36)}`,
    name: firstSheetName?.slice(0, 20) || '导入工作表',
    rowCount: maxRow,
    colCount: maxCol,
    colWidths: {},
    rowHeights: {},
    colTypes,
    frozenRows: 0,
    frozenCols: 0,
    cells,
  };
}
