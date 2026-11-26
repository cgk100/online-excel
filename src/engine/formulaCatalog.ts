import type { CellCoord, SelectionRange, SheetData } from '../types/spreadsheet';
import {
  cellKey,
  colIndexToLetter,
  evaluateCell,
  formatCellAddress,
  letterToColIndex,
  type EvalContext,
} from './formula';

export interface FormulaFunctionMeta {
  name: string;
  label: string;
  signature: string;
  params: string[];
  description: string;
  category: 'agg' | 'logic' | 'math' | 'text' | 'date';
  zeroArgs?: boolean;
}

export const FORMULA_CATALOG: FormulaFunctionMeta[] = [
  {
    name: 'SUM',
    label: '求和',
    signature: 'SUM(区域或数值1, [区域或数值2], ...)',
    params: ['区域或数值1', '[区域或数值2]', '...'],
    description: '计算选定单元格或区域内所有数值的总和',
    category: 'agg',
  },
  {
    name: 'AVERAGE',
    label: '平均值',
    signature: 'AVERAGE(区域或数值1, [区域或数值2], ...)',
    params: ['区域或数值1', '[区域或数值2]', '...'],
    description: '计算所有数值参数的算术平均值',
    category: 'agg',
  },
  {
    name: 'COUNT',
    label: '数值计数',
    signature: 'COUNT(区域1, [区域2], ...)',
    params: ['区域1', '[区域2]', '...'],
    description: '统计区域中包含数字的单元格数量',
    category: 'agg',
  },
  {
    name: 'COUNTA',
    label: '非空计数',
    signature: 'COUNTA(区域1, [区域2], ...)',
    params: ['区域1', '[区域2]', '...'],
    description: '统计区域内非空单元格的数量',
    category: 'agg',
  },
  {
    name: 'MAX',
    label: '最大值',
    signature: 'MAX(区域或数值1, [区域或数值2], ...)',
    params: ['区域或数值1', '[区域或数值2]', '...'],
    description: '返回区域或一组数值中的最大值',
    category: 'agg',
  },
  {
    name: 'MIN',
    label: '最小值',
    signature: 'MIN(区域或数值1, [区域或数值2], ...)',
    params: ['区域或数值1', '[区域或数值2]', '...'],
    description: '返回区域或一组数值中的最小值',
    category: 'agg',
  },
  {
    name: 'COUNTIF',
    label: '条件计数',
    signature: 'COUNTIF(区域, 条件)',
    params: ['区域', '条件'],
    description: '统计满足条件（如 ">100" 或 "正常"）的单元格数量',
    category: 'agg',
  },
  {
    name: 'SUMIF',
    label: '条件求和',
    signature: 'SUMIF(条件区域, 条件, [求和区域])',
    params: ['条件区域', '条件', '[求和区域]'],
    description: '对满足指定条件的对应单元格求总和',
    category: 'agg',
  },
  {
    name: 'IF',
    label: '条件判断',
    signature: 'IF(判断条件, 成立时返回值, [不成立时返回值])',
    params: ['判断条件', '成立时返回值', '[不成立时返回值]'],
    description: '根据条件真假返回不同结果',
    category: 'logic',
  },
  {
    name: 'IFERROR',
    label: '容错处理',
    signature: 'IFERROR(表达式, [出错时替代值])',
    params: ['表达式', '[出错时替代值]'],
    description: '当公式返回错误时返回指定的替代内容',
    category: 'logic',
  },
  {
    name: 'AND',
    label: '全部满足',
    signature: 'AND(条件1, [条件2], ...)',
    params: ['条件1', '[条件2]', '...'],
    description: '所有条件都为真时返回 TRUE',
    category: 'logic',
  },
  {
    name: 'OR',
    label: '任一满足',
    signature: 'OR(条件1, [条件2], ...)',
    params: ['条件1', '[条件2]', '...'],
    description: '任一条件为真时返回 TRUE',
    category: 'logic',
  },
  {
    name: 'NOT',
    label: '逻辑取反',
    signature: 'NOT(条件)',
    params: ['条件'],
    description: '将逻辑值取反（TRUE 变 FALSE）',
    category: 'logic',
  },
  {
    name: 'ROUND',
    label: '四舍五入',
    signature: 'ROUND(数值, [保留小数位数])',
    params: ['数值', '[保留小数位数]'],
    description: '按指定小数位数四舍五入（默认 0 位）',
    category: 'math',
  },
  {
    name: 'ABS',
    label: '绝对值',
    signature: 'ABS(数值)',
    params: ['数值'],
    description: '返回数字的绝对值',
    category: 'math',
  },
  {
    name: 'INT',
    label: '向下取整',
    signature: 'INT(数值)',
    params: ['数值'],
    description: '返回不大于该数的最大整数',
    category: 'math',
  },
  {
    name: 'MOD',
    label: '取余数',
    signature: 'MOD(被除数, 除数)',
    params: ['被除数', '除数'],
    description: '返回两数相除后的余数',
    category: 'math',
  },
  {
    name: 'POWER',
    label: '幂运算',
    signature: 'POWER(底数, 指数)',
    params: ['底数', '指数'],
    description: '计算底数的指定次幂',
    category: 'math',
  },
  {
    name: 'SQRT',
    label: '平方根',
    signature: 'SQRT(数值)',
    params: ['数值'],
    description: '计算非负数的算术平方根',
    category: 'math',
  },
  {
    name: 'CONCAT',
    label: '文本合并',
    signature: 'CONCAT(文本1, [文本2], ...)',
    params: ['文本1', '[文本2]', '...'],
    description: '将多个单元格或字符串连接为一段文本',
    category: 'text',
  },
  {
    name: 'CONCATENATE',
    label: '文本连接',
    signature: 'CONCATENATE(文本1, [文本2], ...)',
    params: ['文本1', '[文本2]', '...'],
    description: '将多个文本项合并为一个字符串',
    category: 'text',
  },
  {
    name: 'LEN',
    label: '字符长度',
    signature: 'LEN(文本)',
    params: ['文本'],
    description: '返回文本字符串的字符个数',
    category: 'text',
  },
  {
    name: 'LEFT',
    label: '左侧截取',
    signature: 'LEFT(文本, [截取长度])',
    params: ['文本', '[截取长度]'],
    description: '从文本左侧起截取指定数量的字符',
    category: 'text',
  },
  {
    name: 'RIGHT',
    label: '右侧截取',
    signature: 'RIGHT(文本, [截取长度])',
    params: ['文本', '[截取长度]'],
    description: '从文本右侧起截取指定数量的字符',
    category: 'text',
  },
  {
    name: 'MID',
    label: '中间截取',
    signature: 'MID(文本, 起始位置, 截取长度)',
    params: ['文本', '起始位置', '截取长度'],
    description: '从指定位置（从 1 开始）截取指定长度字符',
    category: 'text',
  },
  {
    name: 'TRIM',
    label: '去除首尾空格',
    signature: 'TRIM(文本)',
    params: ['文本'],
    description: '移除文本首尾多余空白字符',
    category: 'text',
  },
  {
    name: 'UPPER',
    label: '转大写',
    signature: 'UPPER(文本)',
    params: ['文本'],
    description: '将英文文本转换为全部大写',
    category: 'text',
  },
  {
    name: 'LOWER',
    label: '转小写',
    signature: 'LOWER(文本)',
    params: ['文本'],
    description: '将英文文本转换为全部小写',
    category: 'text',
  },
  {
    name: 'TODAY',
    label: '今天日期',
    signature: 'TODAY()',
    params: [],
    description: '返回当前日期（YYYY-MM-DD）',
    category: 'date',
    zeroArgs: true,
  },
  {
    name: 'NOW',
    label: '当前时间',
    signature: 'NOW()',
    params: [],
    description: '返回当前日期与时间',
    category: 'date',
    zeroArgs: true,
  },
  {
    name: 'AVG',
    label: '平均值 (简写)',
    signature: 'AVG(区域或数值1, [区域或数值2], ...)',
    params: ['区域或数值1', '[区域或数值2]', '...'],
    description: '与 AVERAGE 相同，计算算术平均值',
    category: 'agg',
  },
];

const FEATURED_FN_NAMES = [
  'SUM',
  'AVERAGE',
  'COUNT',
  'IF',
  'COUNTIF',
  'SUMIF',
  'MAX',
  'MIN',
  'IFERROR',
  'TODAY',
];

export type FormulaCursorContext =
  | {
      kind: 'autocomplete';
      prefix: string;
      replaceStart: number;
      replaceEnd: number;
      matches: FormulaFunctionMeta[];
    }
  | {
      kind: 'signature';
      fn: FormulaFunctionMeta;
      activeParamIndex: number;
    }
  | null;

export function isInsideFormulaString(formula: string, cursorPos: number): boolean {
  let inQuotes = false;
  for (let i = 0; i < Math.min(cursorPos, formula.length); i++) {
    if (formula[i] === '"') {
      if (inQuotes && formula[i + 1] === '"') {
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    }
  }
  return inQuotes;
}

export function analyzeFormulaCursor(
  formula: string,
  cursorPos: number
): FormulaCursorContext {
  if (!formula.startsWith('=')) return null;
  const pos = Math.max(0, Math.min(cursorPos, formula.length));
  if (pos === 0 || isInsideFormulaString(formula, pos)) return null;

  const before = formula.slice(0, pos);
  const after = formula.slice(pos);

  // Just typed "=" -> show top recommended functions
  if (before.trim() === '=' && after.trim() === '') {
    const featured = FEATURED_FN_NAMES.map((name) =>
      FORMULA_CATALOG.find((f) => f.name === name)
    ).filter((f): f is FormulaFunctionMeta => Boolean(f));
    return {
      kind: 'autocomplete',
      prefix: '',
      replaceStart: pos,
      replaceEnd: pos,
      matches: featured,
    };
  }

  // Check if cursor is typing a function identifier (not right after '!' sheet prefix, and not followed immediately by '(')
  const identMatch = before.match(/(?:^|[=(,+\-*/^&<>!\s])([A-Za-z]+)$/);
  if (identMatch && !after.startsWith('(')) {
    const rawIdent = identMatch[1];
    const replaceStart = pos - rawIdent.length;
    const charBeforeIdent = replaceStart > 0 ? formula[replaceStart - 1] : '';
    if (charBeforeIdent !== '!') {
      const q = rawIdent.toUpperCase();
      // Only treat as function autocomplete if it matches at least one function prefix
      // (and not clearly a cell address like "A1" which ends with digits anyway)
      const matches = FORMULA_CATALOG.filter(
        (f) => f.name.startsWith(q) || f.label.includes(rawIdent)
      ).sort((a, b) => {
        const aExact = a.name === q ? 0 : a.name.startsWith(q) ? 1 : 2;
        const bExact = b.name === q ? 0 : b.name.startsWith(q) ? 1 : 2;
        if (aExact !== bExact) return aExact - bExact;
        return a.name.length - b.name.length;
      });
      if (matches.length > 0) {
        return {
          kind: 'autocomplete',
          prefix: rawIdent,
          replaceStart,
          replaceEnd: pos,
          matches: matches.slice(0, 8),
        };
      }
    }
  }

  // Otherwise check if cursor is inside an open function call: FUNC(..., |)
  const stack: { fnName: string; argIndex: number }[] = [];
  let inQuotes = false;
  for (let i = 1; i < pos; i++) {
    const ch = formula[i];
    if (ch === '"') {
      if (inQuotes && formula[i + 1] === '"') {
        i++;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }
    if (inQuotes) continue;

    if (ch === '(') {
      const seg = formula.slice(0, i);
      const fnMatch = seg.match(/([A-Za-z_][A-Za-z0-9_]*)\s*$/);
      stack.push({ fnName: fnMatch ? fnMatch[1].toUpperCase() : '', argIndex: 0 });
    } else if (ch === ')') {
      if (stack.length > 0) stack.pop();
    } else if (ch === ',' && stack.length > 0) {
      stack[stack.length - 1].argIndex += 1;
    }
  }

  for (let s = stack.length - 1; s >= 0; s--) {
    const top = stack[s];
    if (!top.fnName) continue;
    const meta = FORMULA_CATALOG.find((f) => f.name === top.fnName);
    if (meta) {
      return {
        kind: 'signature',
        fn: meta,
        activeParamIndex: top.argIndex,
      };
    }
  }

  return null;
}

export interface PickTargetSpan {
  action: 'insert' | 'replace';
  start: number;
  end: number;
}

export function resolveFormulaPickSpan(
  formula: string,
  cursorPos: number,
  activePickSpan: { start: number; end: number } | null
): PickTargetSpan | null {
  if (!formula.startsWith('=')) return null;
  const pos = Math.max(0, Math.min(cursorPos, formula.length));
  if (pos === 0 || isInsideFormulaString(formula, pos)) return null;

  if (
    activePickSpan &&
    activePickSpan.start >= 1 &&
    activePickSpan.end <= formula.length &&
    pos >= activePickSpan.start &&
    pos <= activePickSpan.end
  ) {
    const currentSlice = formula.slice(activePickSpan.start, activePickSpan.end);
    if (/^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?$/.test(currentSlice)) {
      return {
        action: 'replace',
        start: activePickSpan.start,
        end: activePickSpan.end,
      };
    }
  }

  const before = formula.slice(0, pos).trimEnd();
  if (before.length === 0) return null;
  const lastCh = before[before.length - 1];
  if ('=(,+-*/^&<>!:'.includes(lastCh)) {
    return {
      action: 'insert',
      start: pos,
      end: pos,
    };
  }

  return null;
}

export function formatPickedRangeRef(start: CellCoord, end: CellCoord): string {
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);
  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);
  if (minRow === maxRow && minCol === maxCol) {
    return formatCellAddress(minRow, minCol);
  }
  return `${formatCellAddress(minRow, minCol)}:${formatCellAddress(maxRow, maxCol)}`;
}

export interface FormulaRefHighlight {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
  token: string;
  color: string;
}

const REF_HIGHLIGHT_COLORS = [
  '#2563eb',
  '#d97706',
  '#7c3aed',
  '#0891b2',
  '#db2777',
  '#059669',
];

export function extractFormulaReferences(formula: string): FormulaRefHighlight[] {
  if (!formula.startsWith('=')) return [];
  const results: FormulaRefHighlight[] = [];
  let i = 1;
  let colorIdx = 0;

  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      i++;
      while (i < formula.length) {
        if (formula[i] === '"' && formula[i + 1] === '"') i += 2;
        else if (formula[i] === '"') {
          i++;
          break;
        } else i++;
      }
      continue;
    }
    if (ch === "'") {
      i++;
      while (i < formula.length && formula[i] !== "'") i++;
      if (formula[i] === "'") i++;
      continue;
    }

    const rest = formula.slice(i);
    // Skip cross-sheet references like Sheet2!A1
    if (i > 0 && formula[i - 1] === '!') {
      const skipMatch = rest.match(/^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?/);
      if (skipMatch) {
        i += skipMatch[0].length;
        continue;
      }
    }

    const refMatch = rest.match(
      /^(\$?([A-Za-z]{1,3})\$?([1-9][0-9]*))(?::(\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)))?(?![A-Za-z0-9_(])/
    );
    if (refMatch && (i === 1 || !/[A-Za-z0-9_!]/.test(formula[i - 1]))) {
      // Ensure this isn't followed by '!' (sheet prefix)
      const afterTokenIdx = i + refMatch[0].length;
      if (formula[afterTokenIdx] !== '!') {
        const c1 = letterToColIndex(refMatch[2]);
        const r1 = parseInt(refMatch[3], 10) - 1;
        const c2 = refMatch[5] ? letterToColIndex(refMatch[5]) : c1;
        const r2 = refMatch[6] ? parseInt(refMatch[6], 10) - 1 : r1;
        if (c1 >= 0 && r1 >= 0 && c2 >= 0 && r2 >= 0) {
          results.push({
            minRow: Math.min(r1, r2),
            maxRow: Math.max(r1, r2),
            minCol: Math.min(c1, c2),
            maxCol: Math.max(c1, c2),
            token: refMatch[0],
            color: REF_HIGHLIGHT_COLORS[colorIdx % REF_HIGHLIGHT_COLORS.length],
          });
          colorIdx++;
        }
      }
      i += refMatch[0].length;
      continue;
    }
    i++;
  }

  return results;
}

/**
 * Balance unclosed trailing parentheses when committing a formula (e.g. "=SUM(C1:C6" -> "=SUM(C1:C6)").
 */
export function balanceFormulaParens(raw: string): string {
  if (!raw.startsWith('=')) return raw;
  const trimmed = raw.trimEnd();
  if (/[=(,+\-*/^&<>!]\s*$/.test(trimmed)) return raw;

  let open = 0;
  let inQuotes = false;
  for (let i = 1; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (ch === '"') {
      if (inQuotes && trimmed[i + 1] === '"') i++;
      else inQuotes = !inQuotes;
      continue;
    }
    if (inQuotes) continue;
    if (ch === '(') open++;
    else if (ch === ')' && open > 0) open--;
  }
  if (open <= 0) return raw;
  return trimmed + ')'.repeat(open);
}

export interface SuggestedFormulaRange {
  id: string;
  label: string;
  refText: string;
  range: SelectionRange;
}

const NUMERIC_PREF_FNS = new Set([
  'SUM',
  'AVERAGE',
  'AVG',
  'COUNT',
  'MAX',
  'MIN',
  'SUMIF',
  'ROUND',
]);

function isPopulatedCell(sheet: SheetData, r: number, c: number): boolean {
  const cell = sheet.cells[cellKey(r, c)];
  return Boolean(cell && cell.raw.trim() !== '');
}

function isNumericValueCell(
  sheet: SheetData,
  evalCtx: EvalContext,
  r: number,
  c: number
): boolean {
  if (!isPopulatedCell(sheet, r, c)) return false;
  const val = evaluateCell(evalCtx, sheet.id, r, c);
  return typeof val === 'number' && Number.isFinite(val);
}

export function getColumnDataRange(
  sheet: SheetData,
  evalCtx: EvalContext,
  col: number,
  excludeCoord?: CellCoord | null
): { refText: string; range: SelectionRange } {
  const colType = sheet.colTypes?.[col]?.type;
  let minNum = Infinity;
  let maxNum = -1;
  let minAny = Infinity;
  let maxAny = -1;

  for (const k of Object.keys(sheet.cells)) {
    const [rStr, cStr] = k.split(',');
    const r = Number(rStr);
    const c = Number(cStr);
    if (c !== col) continue;
    if (excludeCoord && excludeCoord.row === r && excludeCoord.col === c) continue;
    if (!isPopulatedCell(sheet, r, c)) continue;
    if (r < minAny) minAny = r;
    if (r > maxAny) maxAny = r;
    if (isNumericValueCell(sheet, evalCtx, r, c)) {
      if (r < minNum) minNum = r;
      if (r > maxNum) maxNum = r;
    }
  }

  const useNumeric = maxNum >= 0 && colType !== 'text';
  const startRow = useNumeric ? minNum : maxAny >= 0 ? minAny : 0;
  const endRow = useNumeric
    ? maxNum
    : maxAny >= 0
    ? maxAny
    : Math.max(0, Math.min(sheet.rowCount - 1, 19));

  const range: SelectionRange = {
    start: { row: startRow, col },
    end: { row: endRow, col },
  };
  return {
    refText: formatPickedRangeRef(range.start, range.end),
    range,
  };
}

export function getRowDataRange(
  sheet: SheetData,
  row: number,
  excludeCoord?: CellCoord | null
): { refText: string; range: SelectionRange } {
  let minCol = Infinity;
  let maxCol = -1;

  for (const k of Object.keys(sheet.cells)) {
    const [rStr, cStr] = k.split(',');
    const r = Number(rStr);
    const c = Number(cStr);
    if (r !== row) continue;
    if (excludeCoord && excludeCoord.row === r && excludeCoord.col === c) continue;
    if (!isPopulatedCell(sheet, r, c)) continue;
    if (c < minCol) minCol = c;
    if (c > maxCol) maxCol = c;
  }

  const startCol = maxCol >= 0 ? minCol : 0;
  const endCol = maxCol >= 0 ? maxCol : Math.max(0, sheet.colCount - 1);
  const range: SelectionRange = {
    start: { row, col: startCol },
    end: { row, col: endCol },
  };
  return {
    refText: formatPickedRangeRef(range.start, range.end),
    range,
  };
}

export function computeSuggestedRanges(
  sheet: SheetData,
  evalCtx: EvalContext,
  editingCoord: CellCoord,
  fnName?: string
): SuggestedFormulaRange[] {
  const upperFn = (fnName || '').toUpperCase();
  if (upperFn === 'TODAY' || upperFn === 'NOW') return [];

  const preferNumeric = NUMERIC_PREF_FNS.has(upperFn);
  const results: SuggestedFormulaRange[] = [];
  const seenRefs = new Set<string>();

  const pushSuggestion = (id: string, label: string, range: SelectionRange) => {
    const refText = formatPickedRangeRef(range.start, range.end);
    if (seenRefs.has(refText)) return;
    seenRefs.add(refText);
    results.push({ id, label, refText, range });
  };

  // 1. Contiguous block directly above editing cell
  if (editingCoord.row > 0) {
    let r = editingCoord.row - 1;
    let foundNum = false;
    while (r >= 0 && isNumericValueCell(sheet, evalCtx, r, editingCoord.col)) {
      foundNum = true;
      r--;
    }
    if (foundNum) {
      pushSuggestion('above-num', '上方连续数值', {
        start: { row: r + 1, col: editingCoord.col },
        end: { row: editingCoord.row - 1, col: editingCoord.col },
      });
    } else if (!preferNumeric) {
      let rAny = editingCoord.row - 1;
      let foundAny = false;
      while (rAny >= 0 && isPopulatedCell(sheet, rAny, editingCoord.col)) {
        foundAny = true;
        rAny--;
      }
      if (foundAny) {
        pushSuggestion('above-any', '上方连续数据', {
          start: { row: rAny + 1, col: editingCoord.col },
          end: { row: editingCoord.row - 1, col: editingCoord.col },
        });
      }
    }
  }

  // 2. Contiguous block directly to the left of editing cell
  if (editingCoord.col > 0) {
    let c = editingCoord.col - 1;
    let foundNum = false;
    while (c >= 0 && isNumericValueCell(sheet, evalCtx, editingCoord.row, c)) {
      foundNum = true;
      c--;
    }
    if (foundNum) {
      pushSuggestion('left-num', '左侧连续数值', {
        start: { row: editingCoord.row, col: c + 1 },
        end: { row: editingCoord.row, col: editingCoord.col - 1 },
      });
    } else if (!preferNumeric) {
      let cAny = editingCoord.col - 1;
      let foundAny = false;
      while (cAny >= 0 && isPopulatedCell(sheet, editingCoord.row, cAny)) {
        foundAny = true;
        cAny--;
      }
      if (foundAny) {
        pushSuggestion('left-any', '左侧连续数据', {
          start: { row: editingCoord.row, col: cAny + 1 },
          end: { row: editingCoord.row, col: editingCoord.col - 1 },
        });
      }
    }
  }

  // 3. Same-row numeric / populated data range across other columns (useful for horizontal summaries)
  const rowCells: number[] = [];
  for (let c = 0; c < sheet.colCount; c++) {
    if (c === editingCoord.col) continue;
    if (
      preferNumeric
        ? isNumericValueCell(sheet, evalCtx, editingCoord.row, c)
        : isPopulatedCell(sheet, editingCoord.row, c)
    ) {
      rowCells.push(c);
    }
  }
  if (rowCells.length >= 2) {
    const minC = rowCells[0];
    const maxC = rowCells[rowCells.length - 1];
    // Only add if it's contiguous or adds value over left-num
    pushSuggestion('row-data', `第 ${editingCoord.row + 1} 行数据`, {
      start: { row: editingCoord.row, col: minC },
      end: { row: editingCoord.row, col: maxC },
    });
  }

  // 4. Column-level populated data ranges labeled by column header
  const colCandidates: { col: number; dist: number; hasNum: boolean; count: number; range: SelectionRange }[] = [];
  for (let c = 0; c < sheet.colCount; c++) {
    let minNum = Infinity;
    let maxNum = -1;
    let numCount = 0;
    let minAny = Infinity;
    let maxAny = -1;
    let anyCount = 0;

    for (const k of Object.keys(sheet.cells)) {
      const [rStr, cStr] = k.split(',');
      const r = Number(rStr);
      const col = Number(cStr);
      if (col !== c) continue;
      if (r === editingCoord.row && col === editingCoord.col) continue;
      if (!isPopulatedCell(sheet, r, col)) continue;
      anyCount++;
      if (r < minAny) minAny = r;
      if (r > maxAny) maxAny = r;
      if (isNumericValueCell(sheet, evalCtx, r, col)) {
        numCount++;
        if (r < minNum) minNum = r;
        if (r > maxNum) maxNum = r;
      }
    }

    if (preferNumeric && numCount === 0) continue;
    if (!preferNumeric && anyCount === 0) continue;

    const startR = numCount > 0 && preferNumeric ? minNum : numCount > 0 && anyCount === numCount ? minNum : minAny;
    const endR = numCount > 0 && preferNumeric ? maxNum : numCount > 0 && anyCount === numCount ? maxNum : maxAny;
    if (endR < startR) continue;

    colCandidates.push({
      col: c,
      dist: c === editingCoord.col ? -1 : Math.abs(editingCoord.col - c),
      hasNum: numCount > 0,
      count: preferNumeric ? numCount : anyCount,
      range: { start: { row: startR, col: c }, end: { row: endR, col: c } },
    });
  }

  colCandidates.sort((a, b) => {
    if (a.dist !== b.dist) return a.dist - b.dist;
    return b.count - a.count;
  });

  for (const item of colCandidates) {
    if (results.length >= 6) break;
    const colTitle = sheet.colTypes?.[item.col]?.title?.trim();
    const colLetter = colIndexToLetter(item.col);
    const label =
      item.col === editingCoord.col
        ? `本列全部 (${colTitle || colLetter})`
        : colTitle
        ? `${colTitle} (${colLetter}列)`
        : `${colLetter} 列数据`;
    pushSuggestion(`col-${item.col}`, label, item.range);
  }

  return results.slice(0, 6);
}
