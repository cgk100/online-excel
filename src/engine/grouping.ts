import type { GroupRule, SheetData } from '../types/spreadsheet';
import {
  cellKey,
  colIndexToLetter,
  evaluateCell,
  formatDisplayValue,
  resolveEffectiveDecimals,
  resolveEffectiveFormat,
  type EvalContext,
} from './formula';

export const GROUP_HEADER_HEIGHT = 34;

export type DisplayRow =
  | {
      kind: 'data';
      rowIndex: number;
      level: number;
    }
  | {
      kind: 'group-header';
      groupKey: string;
      level: number;
      col: number;
      colTitle: string;
      valueLabel: string;
      rawGroupValue: string;
      count: number;
      collapsed: boolean;
      summaries: Record<number, string>;
      groupPathValues: { col: number; raw: string }[];
    };

function computeGroupSummaries(
  sheet: SheetData,
  evalCtx: EvalContext,
  rowIndices: number[],
  groupedCols: Set<number>,
  maxCol: number
): Record<number, string> {
  const summaries: Record<number, string> = {};

  for (let c = 0; c <= maxCol; c++) {
    if (groupedCols.has(c)) continue;
    const colSchema = sheet.colTypes?.[c];
    const type = colSchema?.type;
    // Skip non-aggregatable business types
    if (
      type === 'text' ||
      type === 'select' ||
      type === 'multi_select' ||
      type === 'person' ||
      type === 'date' ||
      type === 'boolean' ||
      type === 'url' ||
      type === 'phone' ||
      type === 'email' ||
      type === 'location' ||
      type === 'barcode' ||
      type === 'auto_number'
    ) {
      continue;
    }

    let sum = 0;
    let numCount = 0;
    let firstFormat = resolveEffectiveFormat(undefined, colSchema);
    let firstDecimals = resolveEffectiveDecimals(undefined, colSchema, firstFormat);

    for (const r of rowIndices) {
      const cell = sheet.cells[cellKey(r, c)];
      if (!cell || cell.raw === '') continue;
      const val = evaluateCell(evalCtx, sheet.id, r, c);
      if (typeof val === 'number' && Number.isFinite(val)) {
        sum += val;
        numCount++;
        if (firstFormat === 'general' && cell.style?.numberFormat) {
          firstFormat = resolveEffectiveFormat(cell.style.numberFormat, colSchema);
          firstDecimals = resolveEffectiveDecimals(cell.style, colSchema, firstFormat);
        } else if (firstDecimals === undefined && cell.style?.decimals !== undefined) {
          firstDecimals = resolveEffectiveDecimals(cell.style, colSchema, firstFormat);
        }
      }
    }

    if (numCount === 0) continue;

    if (type === 'percent' || type === 'progress' || firstFormat === 'percent' || firstFormat === 'progress') {
      const avg = sum / numCount;
      summaries[c] = `均值 ${formatDisplayValue(avg, firstFormat, firstDecimals)}`;
    } else {
      summaries[c] = `求和 ${formatDisplayValue(sum, firstFormat, firstDecimals)}`;
    }
  }

  return summaries;
}

export function buildDisplayRows(
  sheet: SheetData,
  evalCtx: EvalContext,
  groupBy: GroupRule[] | undefined,
  collapsedKeys: Set<string>,
  extraRowIndices?: number[]
): {
  displayRows: DisplayRow[];
  allGroupKeys: string[];
} {
  if (!groupBy || groupBy.length === 0) {
    const rows: DisplayRow[] = [];
    for (let r = 0; r < sheet.rowCount; r++) {
      rows.push({ kind: 'data', rowIndex: r, level: 0 });
    }
    return { displayRows: rows, allGroupKeys: [] };
  }

  const headerRowEnd = 0;
  const displayRows: DisplayRow[] = [];
  const allGroupKeys: string[] = [];

  // Collect all non-empty data rows & max used col
  const nonEmptyRowsSet = new Set<number>();
  let maxCol = 6;
  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (!cell || cell.raw === '') continue;
    const [rStr, cStr] = k.split(',');
    const r = Number(rStr);
    const c = Number(cStr);
    if (r >= headerRowEnd) nonEmptyRowsSet.add(r);
    if (c > maxCol) maxCol = c;
  }

  if (extraRowIndices) {
    for (const r of extraRowIndices) {
      if (r >= headerRowEnd && r < sheet.rowCount) {
        nonEmptyRowsSet.add(r);
      }
    }
  }

  const dataRowIndices = Array.from(nonEmptyRowsSet).sort((a, b) => a - b);
  const groupedCols = new Set(groupBy.map((g) => g.col));
  maxCol = Math.min(sheet.colCount - 1, maxCol);

  function recurse(
    rows: number[],
    level: number,
    parentKey: string,
    pathValues: { col: number; raw: string }[]
  ) {
    const rule = groupBy![level];
    const colTitle =
      sheet.colTypes?.[rule.col]?.title?.trim() ||
      `第 ${colIndexToLetter(rule.col)} 列`;
    const colSchema = sheet.colTypes?.[rule.col];

    const buckets = new Map<
      string,
      { rawValue: string; label: string; sortNum: number | null; rows: number[] }
    >();

    for (const r of rows) {
      const cell = sheet.cells[cellKey(r, rule.col)];
      const val = cell ? evaluateCell(evalCtx, sheet.id, r, rule.col) : null;
      const rawValue =
        val === null || val === undefined || val === '' ? '' : String(val);
      const effFormat = resolveEffectiveFormat(cell?.style?.numberFormat, colSchema);
      const effDecimals = resolveEffectiveDecimals(cell?.style, colSchema, effFormat);
      const label =
        rawValue === ''
          ? '(空白)'
          : formatDisplayValue(val, effFormat, effDecimals);

      let bucket = buckets.get(rawValue);
      if (!bucket) {
        bucket = {
          rawValue,
          label,
          sortNum: typeof val === 'number' && Number.isFinite(val) ? val : null,
          rows: [],
        };
        buckets.set(rawValue, bucket);
      }
      bucket.rows.push(r);
    }

    const sortedBuckets = Array.from(buckets.values()).sort((a, b) => {
      if (a.rawValue === '' && b.rawValue !== '') return 1;
      if (b.rawValue === '' && a.rawValue !== '') return -1;
      let cmp = 0;
      if (a.sortNum !== null && b.sortNum !== null) {
        cmp = a.sortNum - b.sortNum;
      } else {
        cmp = a.label.localeCompare(b.label, 'zh-CN');
      }
      return rule.order === 'asc' ? cmp : -cmp;
    });

    for (const bucket of sortedBuckets) {
      const groupKey = `${parentKey}|${rule.col}:${bucket.rawValue}`;
      allGroupKeys.push(groupKey);
      const collapsed = collapsedKeys.has(groupKey);
      const nextPath = [...pathValues, { col: rule.col, raw: bucket.rawValue }];

      displayRows.push({
        kind: 'group-header',
        groupKey,
        level,
        col: rule.col,
        colTitle,
        valueLabel: bucket.label,
        rawGroupValue: bucket.rawValue,
        count: bucket.rows.length,
        collapsed,
        summaries: computeGroupSummaries(
          sheet,
          evalCtx,
          bucket.rows,
          groupedCols,
          maxCol
        ),
        groupPathValues: nextPath,
      });

      if (!collapsed) {
        if (level + 1 < groupBy!.length) {
          recurse(bucket.rows, level + 1, groupKey, nextPath);
        } else {
          for (const r of bucket.rows) {
            displayRows.push({ kind: 'data', rowIndex: r, level: level + 1 });
          }
        }
      }
    }
  }

  if (dataRowIndices.length > 0) {
    recurse(dataRowIndices, 0, 'root', []);
  }

  return { displayRows, allGroupKeys };
}

export function findNextEmptyRowIndex(sheet: SheetData): number {
  let maxRow = -1;
  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (!cell || cell.raw === '') continue;
    const [rStr] = k.split(',');
    const r = Number(rStr);
    if (r > maxRow) maxRow = r;
  }
  return Math.min(sheet.rowCount - 1, maxRow + 1);
}
