import type {
  CellCoord,
  CellData,
  CellStyle,
  ColumnSchema,
  NumberFormatType,
  SelectionRange,
  SheetData,
  WorkbookData,
} from '../types/spreadsheet.ts';

export function colIndexToLetter(col: number): string {
  let result = '';
  let n = col + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function letterToColIndex(letters: string): number {
  const clean = letters.toUpperCase().replace(/[^A-Z]/g, '');
  let col = 0;
  for (let i = 0; i < clean.length; i++) {
    col = col * 26 + (clean.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function cellKey(row: number, col: number): string {
  return `${row},${col}`;
}

export function formatCellAddress(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function parseCellAddress(addr: string): CellCoord | null {
  const match = addr.trim().match(/^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/);
  if (!match) return null;
  const col = letterToColIndex(match[1]);
  const row = parseInt(match[2], 10) - 1;
  if (col < 0 || row < 0) return null;
  return { row, col };
}

export function normalizeRange(range: SelectionRange): {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
} {
  return {
    minRow: Math.min(range.start.row, range.end.row),
    maxRow: Math.max(range.start.row, range.end.row),
    minCol: Math.min(range.start.col, range.end.col),
    maxCol: Math.max(range.start.col, range.end.col),
  };
}

export function formatRangeLabel(range: SelectionRange | null): string {
  if (!range) return 'A1';
  const { minRow, maxRow, minCol, maxCol } = normalizeRange(range);
  if (minRow === maxRow && minCol === maxCol) {
    return formatCellAddress(minRow, minCol);
  }
  return `${formatCellAddress(minRow, minCol)}:${formatCellAddress(maxRow, maxCol)}`;
}

/**
 * Shift relative cell references in a formula when autofilling or copying.
 * Respects $ absolute markers (e.g., $A$1, $A1, A$1).
 */
export function shiftFormulaReferences(
  formula: string,
  rowDelta: number,
  colDelta: number
): string {
  if (!formula.startsWith('=')) return formula;

  // Avoid modifying string literals inside quotes
  let out = '';
  let i = 0;
  while (i < formula.length) {
    if (formula[i] === '"') {
      const start = i;
      i++;
      while (i < formula.length && formula[i] !== '"') {
        i++;
      }
      if (i < formula.length) i++;
      out += formula.slice(start, i);
      continue;
    }

    const rest = formula.slice(i);
    // Match optional sheet prefix? Only shift if cell reference token
    const refMatch = rest.match(/^(\$?)([A-Z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(])/i);
    if (refMatch && (i === 0 || !/[A-Za-z0-9_]/.test(formula[i - 1]))) {
      const [, colAbs, colLetters, rowAbs, rowDigits] = refMatch;
      const oldCol = letterToColIndex(colLetters);
      const oldRow = parseInt(rowDigits, 10) - 1;
      const newCol = colAbs ? oldCol : Math.max(0, oldCol + colDelta);
      const newRow = rowAbs ? oldRow : Math.max(0, oldRow + rowDelta);
      out += `${colAbs}${colIndexToLetter(newCol)}${rowAbs}${newRow + 1}`;
      i += refMatch[0].length;
      continue;
    }

    out += formula[i];
    i++;
  }
  return out;
}

export type EvalValue = number | string | boolean | null;

class FormulaError extends Error {
  code: string;
  constructor(code: string) {
    super(code);
    this.code = code;
  }
}

interface Token {
  type: 'number' | 'string' | 'boolean' | 'ident' | 'op' | 'paren' | 'comma' | 'colon' | 'bang';
  value: string;
}

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < expr.length) {
    const ch = expr[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      let str = '';
      i++;
      while (i < expr.length) {
        if (expr[i] === '"' && expr[i + 1] === '"') {
          str += '"';
          i += 2;
        } else if (expr[i] === '"') {
          i++;
          break;
        } else {
          str += expr[i++];
        }
      }
      tokens.push({ type: 'string', value: str });
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      let num = '';
      while (i < expr.length && /[0-9.]/.test(expr[i])) {
        num += expr[i++];
      }
      if (expr[i] === '%') {
        i++;
        tokens.push({ type: 'number', value: String(parseFloat(num) / 100) });
      } else {
        tokens.push({ type: 'number', value: num });
      }
      continue;
    }
    if (ch === '(' || ch === ')') {
      tokens.push({ type: 'paren', value: ch });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'comma', value: ',' });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ type: 'colon', value: ':' });
      i++;
      continue;
    }
    if (ch === '!') {
      tokens.push({ type: 'bang', value: '!' });
      i++;
      continue;
    }
    if (
      (ch === '<' && (expr[i + 1] === '=' || expr[i + 1] === '>')) ||
      (ch === '>' && expr[i + 1] === '=') ||
      (ch === '!' && expr[i + 1] === '=')
    ) {
      tokens.push({ type: 'op', value: expr.slice(i, i + 2) });
      i += 2;
      continue;
    }
    if ('+-*/^&=< >'.includes(ch) && ch !== ' ') {
      tokens.push({ type: 'op', value: ch });
      i++;
      continue;
    }
    if (/[A-Za-z_\u4e00-\u9fa5$]/.test(ch)) {
      let id = '';
      while (i < expr.length && /[A-Za-z0-9_\u4e00-\u9fa5$]/.test(expr[i])) {
        id += expr[i++];
      }
      const upper = id.toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') {
        tokens.push({ type: 'boolean', value: upper });
      } else {
        tokens.push({ type: 'ident', value: id });
      }
      continue;
    }
    // Single-quoted sheet name like 'Q4 预算明细'!A1
    if (ch === "'") {
      let name = '';
      i++;
      while (i < expr.length && expr[i] !== "'") {
        name += expr[i++];
      }
      if (expr[i] === "'") i++;
      tokens.push({ type: 'ident', value: name });
      continue;
    }
    throw new FormulaError('#ERROR!');
  }
  return tokens;
}

function toNumber(v: EvalValue): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === null || v === '') return 0;
  const n = Number(String(v).replace(/,/g, ''));
  if (Number.isNaN(n)) throw new FormulaError('#VALUE!');
  return n;
}

function toStringVal(v: EvalValue): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

function compareValues(a: EvalValue, b: EvalValue): number {
  if (typeof a === 'number' && typeof b === 'number') {
    return a - b;
  }
  if (a === null) a = '';
  if (b === null) b = '';
  const na = typeof a === 'number' ? a : a === '' ? NaN : Number(a);
  const nb = typeof b === 'number' ? b : b === '' ? NaN : Number(b);
  if (!Number.isNaN(na) && !Number.isNaN(nb)) {
    return na - nb;
  }
  return String(a).localeCompare(String(b));
}

export interface EvalContext {
  workbook: WorkbookData;
  cache: Map<string, EvalValue>;
  visiting: Set<string>;
}

export function createEvalContext(workbook: WorkbookData): EvalContext {
  return {
    workbook,
    cache: new Map(),
    visiting: new Set(),
  };
}

export function evaluateCell(
  ctx: EvalContext,
  sheetId: string,
  row: number,
  col: number
): EvalValue {
  const cacheKey = `${sheetId}:${row},${col}`;
  if (ctx.cache.has(cacheKey)) {
    return ctx.cache.get(cacheKey)!;
  }
  if (ctx.visiting.has(cacheKey)) {
    return '#CYCLE!';
  }

  const sheet = ctx.workbook.sheets.find((s) => s.id === sheetId);
  if (!sheet) return '#REF!';

  const cell = sheet.cells[cellKey(row, col)];
  if (!cell || cell.raw === '') {
    ctx.cache.set(cacheKey, null);
    return null;
  }

  const raw = cell.raw;
  if (!raw.startsWith('=')) {
    // Try numeric parse unless formatted explicitly as text
    if (cell.style?.numberFormat === 'text') {
      ctx.cache.set(cacheKey, raw);
      return raw;
    }
    const trimmed = raw.trim();
    if (trimmed !== '' && !Number.isNaN(Number(trimmed))) {
      const num = Number(trimmed);
      ctx.cache.set(cacheKey, num);
      return num;
    }
    if (trimmed.toUpperCase() === 'TRUE') {
      ctx.cache.set(cacheKey, true);
      return true;
    }
    if (trimmed.toUpperCase() === 'FALSE') {
      ctx.cache.set(cacheKey, false);
      return false;
    }
    ctx.cache.set(cacheKey, raw);
    return raw;
  }

  ctx.visiting.add(cacheKey);
  let result: EvalValue;
  try {
    const tokens = tokenize(raw.slice(1));
    if (tokens.length === 0) {
      result = '';
    } else {
      result = evalTokens(tokens, ctx, sheet);
    }
  } catch (err) {
    if (err instanceof FormulaError) {
      result = err.code;
    } else {
      result = '#ERROR!';
    }
  } finally {
    ctx.visiting.delete(cacheKey);
  }

  ctx.cache.set(cacheKey, result);
  return result;
}

type ArgItem = EvalValue | EvalValue[];

function evalTokens(tokens: Token[], ctx: EvalContext, currentSheet: SheetData): EvalValue {
  let pos = 0;

  function peek(): Token | undefined {
    return tokens[pos];
  }
  function consume(): Token {
    return tokens[pos++];
  }

  function resolveSheetByName(name: string): SheetData {
    const found = ctx.workbook.sheets.find(
      (s) => s.name.toLowerCase() === name.toLowerCase()
    );
    if (!found) throw new FormulaError('#REF!');
    return found;
  }

  function parseComparison(): EvalValue {
    let left = parseConcat();
    while (peek()?.type === 'op' && ['=', '<>', '!=', '<', '<=', '>', '>='].includes(peek()!.value)) {
      const op = consume().value;
      const right = parseConcat();
      const cmp = compareValues(left, right);
      if (op === '=') left = cmp === 0;
      else if (op === '<>' || op === '!=') left = cmp !== 0;
      else if (op === '<') left = cmp < 0;
      else if (op === '<=') left = cmp <= 0;
      else if (op === '>') left = cmp > 0;
      else if (op === '>=') left = cmp >= 0;
    }
    return left;
  }

  function parseConcat(): EvalValue {
    let left = parseAddSub();
    while (peek()?.type === 'op' && peek()!.value === '&') {
      consume();
      const right = parseAddSub();
      left = toStringVal(left) + toStringVal(right);
    }
    return left;
  }

  function parseAddSub(): EvalValue {
    let left = parseMulDiv();
    while (peek()?.type === 'op' && (peek()!.value === '+' || peek()!.value === '-')) {
      const op = consume().value;
      const right = parseMulDiv();
      const l = toNumber(left);
      const r = toNumber(right);
      left = op === '+' ? l + r : l - r;
    }
    return left;
  }

  function parseMulDiv(): EvalValue {
    let left = parsePower();
    while (peek()?.type === 'op' && (peek()!.value === '*' || peek()!.value === '/')) {
      const op = consume().value;
      const right = parsePower();
      const l = toNumber(left);
      const r = toNumber(right);
      if (op === '/') {
        if (r === 0) throw new FormulaError('#DIV/0!');
        left = l / r;
      } else {
        left = l * r;
      }
    }
    return left;
  }

  function parsePower(): EvalValue {
    let left = parseUnary();
    while (peek()?.type === 'op' && peek()!.value === '^') {
      consume();
      const right = parseUnary();
      left = Math.pow(toNumber(left), toNumber(right));
    }
    return left;
  }

  function parseUnary(): EvalValue {
    if (peek()?.type === 'op' && (peek()!.value === '-' || peek()!.value === '+')) {
      const op = consume().value;
      const val = parseUnary();
      return op === '-' ? -toNumber(val) : toNumber(val);
    }
    return parsePrimary();
  }

  function collectRangeValues(
    targetSheet: SheetData,
    start: CellCoord,
    end: CellCoord
  ): EvalValue[] {
    const minRow = Math.min(start.row, end.row);
    const maxRow = Math.max(start.row, end.row);
    const minCol = Math.min(start.col, end.col);
    const maxCol = Math.max(start.col, end.col);
    const values: EvalValue[] = [];
    for (let r = minRow; r <= maxRow; r++) {
      for (let c = minCol; c <= maxCol; c++) {
        values.push(evaluateCell(ctx, targetSheet.id, r, c));
      }
    }
    return values;
  }

  function parseArgument(): ArgItem {
    // Check if argument is a range like A1:B5 or Sheet2!A1:B5
    const saved = pos;
    if (peek()?.type === 'ident') {
      let targetSheet = currentSheet;
      const firstIdent = consume().value;
      if (peek()?.type === 'bang') {
        consume();
        targetSheet = resolveSheetByName(firstIdent);
        if (peek()?.type !== 'ident') {
          pos = saved;
          return parseComparison();
        }
        const startAddr = consume().value;
        const startCoord = parseCellAddress(startAddr);
        if (startCoord && peek()?.type === 'colon') {
          consume();
          const endToken = peek();
          if (endToken?.type === 'ident') {
            const endCoord = parseCellAddress(consume().value);
            if (endCoord && (!peek() || peek()!.type === 'comma' || (peek()!.type === 'paren' && peek()!.value === ')'))) {
              return collectRangeValues(targetSheet, startCoord, endCoord);
            }
          }
        }
      } else {
        const startCoord = parseCellAddress(firstIdent);
        if (startCoord && peek()?.type === 'colon') {
          consume();
          const endToken = peek();
          if (endToken?.type === 'ident') {
            const endCoord = parseCellAddress(consume().value);
            if (endCoord && (!peek() || peek()!.type === 'comma' || (peek()!.type === 'paren' && peek()!.value === ')'))) {
              return collectRangeValues(targetSheet, startCoord, endCoord);
            }
          }
        }
      }
      pos = saved;
    }
    return parseComparison();
  }

  function flattenNumbers(args: ArgItem[]): number[] {
    const nums: number[] = [];
    for (const arg of args) {
      if (Array.isArray(arg)) {
        for (const v of arg) {
          if (typeof v === 'number') nums.push(v);
        }
      } else if (typeof arg === 'number') {
        nums.push(arg);
      } else if (typeof arg === 'string' && arg.trim() !== '' && !Number.isNaN(Number(arg))) {
        nums.push(Number(arg));
      }
    }
    return nums;
  }

  function flattenAll(args: ArgItem[]): EvalValue[] {
    const out: EvalValue[] = [];
    for (const arg of args) {
      if (Array.isArray(arg)) out.push(...arg);
      else out.push(arg);
    }
    return out;
  }

  function callFunction(name: string, args: ArgItem[]): EvalValue {
    const fn = name.toUpperCase();
    switch (fn) {
      case 'SUM': {
        return flattenNumbers(args).reduce((a, b) => a + b, 0);
      }
      case 'AVERAGE':
      case 'AVG': {
        const nums = flattenNumbers(args);
        if (nums.length === 0) throw new FormulaError('#DIV/0!');
        return nums.reduce((a, b) => a + b, 0) / nums.length;
      }
      case 'MIN': {
        const nums = flattenNumbers(args);
        return nums.length === 0 ? 0 : Math.min(...nums);
      }
      case 'MAX': {
        const nums = flattenNumbers(args);
        return nums.length === 0 ? 0 : Math.max(...nums);
      }
      case 'COUNT': {
        return flattenNumbers(args).length;
      }
      case 'COUNTA': {
        return flattenAll(args).filter((v) => v !== null && v !== '').length;
      }
      case 'COUNTIF': {
        if (args.length < 2) throw new FormulaError('#VALUE!');
        const range = Array.isArray(args[0]) ? args[0] : [args[0]];
        const criteria = Array.isArray(args[1]) ? args[1][0] : args[1];
        return range.filter((v) => matchesCriteria(v, criteria)).length;
      }
      case 'SUMIF': {
        if (args.length < 2) throw new FormulaError('#VALUE!');
        const range = Array.isArray(args[0]) ? args[0] : [args[0]];
        const criteria = Array.isArray(args[1]) ? args[1][0] : args[1];
        const sumRange = args[2] ? (Array.isArray(args[2]) ? args[2] : [args[2]]) : range;
        let total = 0;
        for (let idx = 0; idx < range.length; idx++) {
          if (matchesCriteria(range[idx], criteria)) {
            const val = sumRange[idx];
            if (typeof val === 'number') total += val;
          }
        }
        return total;
      }
      case 'ROUND': {
        const num = toNumber(Array.isArray(args[0]) ? args[0][0] : args[0]);
        const digits = args[1] !== undefined ? toNumber(Array.isArray(args[1]) ? args[1][0] : args[1]) : 0;
        const factor = Math.pow(10, digits);
        return Math.round(num * factor) / factor;
      }
      case 'ABS': {
        return Math.abs(toNumber(Array.isArray(args[0]) ? args[0][0] : args[0]));
      }
      case 'INT': {
        return Math.floor(toNumber(Array.isArray(args[0]) ? args[0][0] : args[0]));
      }
      case 'MOD': {
        const a = toNumber(Array.isArray(args[0]) ? args[0][0] : args[0]);
        const b = toNumber(Array.isArray(args[1]) ? args[1][0] : args[1]);
        if (b === 0) throw new FormulaError('#DIV/0!');
        return a % b;
      }
      case 'POWER': {
        const a = toNumber(Array.isArray(args[0]) ? args[0][0] : args[0]);
        const b = toNumber(Array.isArray(args[1]) ? args[1][0] : args[1]);
        return Math.pow(a, b);
      }
      case 'SQRT': {
        const a = toNumber(Array.isArray(args[0]) ? args[0][0] : args[0]);
        if (a < 0) throw new FormulaError('#NUM!');
        return Math.sqrt(a);
      }
      case 'IF': {
        const cond = Array.isArray(args[0]) ? args[0][0] : args[0];
        const truthy = Boolean(cond);
        if (truthy) {
          return args[1] !== undefined ? (Array.isArray(args[1]) ? args[1][0] : args[1]) : true;
        }
        return args[2] !== undefined ? (Array.isArray(args[2]) ? args[2][0] : args[2]) : false;
      }
      case 'AND': {
        return flattenAll(args).every((v) => Boolean(v));
      }
      case 'OR': {
        return flattenAll(args).some((v) => Boolean(v));
      }
      case 'NOT': {
        const v = Array.isArray(args[0]) ? args[0][0] : args[0];
        return !Boolean(v);
      }
      case 'IFERROR': {
        const val = Array.isArray(args[0]) ? args[0][0] : args[0];
        const fallback = args[1] !== undefined ? (Array.isArray(args[1]) ? args[1][0] : args[1]) : '';
        if (typeof val === 'string' && val.startsWith('#')) {
          return fallback;
        }
        return val;
      }
      case 'CONCAT':
      case 'CONCATENATE': {
        return flattenAll(args).map(toStringVal).join('');
      }
      case 'LEN': {
        return toStringVal(Array.isArray(args[0]) ? args[0][0] : args[0]).length;
      }
      case 'UPPER': {
        return toStringVal(Array.isArray(args[0]) ? args[0][0] : args[0]).toUpperCase();
      }
      case 'LOWER': {
        return toStringVal(Array.isArray(args[0]) ? args[0][0] : args[0]).toLowerCase();
      }
      case 'TRIM': {
        return toStringVal(Array.isArray(args[0]) ? args[0][0] : args[0]).trim();
      }
      case 'LEFT': {
        const s = toStringVal(Array.isArray(args[0]) ? args[0][0] : args[0]);
        const n = args[1] !== undefined ? toNumber(Array.isArray(args[1]) ? args[1][0] : args[1]) : 1;
        return s.slice(0, Math.max(0, n));
      }
      case 'RIGHT': {
        const s = toStringVal(Array.isArray(args[0]) ? args[0][0] : args[0]);
        const n = args[1] !== undefined ? toNumber(Array.isArray(args[1]) ? args[1][0] : args[1]) : 1;
        return n <= 0 ? '' : s.slice(-n);
      }
      case 'MID': {
        const s = toStringVal(Array.isArray(args[0]) ? args[0][0] : args[0]);
        const start = toNumber(Array.isArray(args[1]) ? args[1][0] : args[1]);
        const len = toNumber(Array.isArray(args[2]) ? args[2][0] : args[2]);
        return s.slice(Math.max(0, start - 1), Math.max(0, start - 1 + len));
      }
      case 'TODAY': {
        const d = new Date();
        return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      }
      case 'NOW': {
        const d = new Date();
        return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
      }
      default:
        throw new FormulaError('#NAME?');
    }
  }

  function parsePrimary(): EvalValue {
    const t = peek();
    if (!t) throw new FormulaError('#ERROR!');

    if (t.type === 'number') {
      consume();
      return parseFloat(t.value);
    }
    if (t.type === 'string') {
      consume();
      return t.value;
    }
    if (t.type === 'boolean') {
      consume();
      return t.value === 'TRUE';
    }
    if (t.type === 'paren' && t.value === '(') {
      consume();
      const val = parseComparison();
      if (peek()?.type !== 'paren' || peek()!.value !== ')') {
        throw new FormulaError('#ERROR!');
      }
      consume();
      return val;
    }
    if (t.type === 'ident') {
      const ident = consume().value;
      // Function call
      if (peek()?.type === 'paren' && peek()!.value === '(') {
        consume();
        const args: ArgItem[] = [];
        if (!(peek()?.type === 'paren' && peek()!.value === ')')) {
          args.push(parseArgument());
          while (peek()?.type === 'comma') {
            consume();
            args.push(parseArgument());
          }
        }
        if (peek()?.type !== 'paren' || peek()!.value !== ')') {
          throw new FormulaError('#ERROR!');
        }
        consume();
        return callFunction(ident, args);
      }

      // Cross-sheet reference: SheetName!A1
      if (peek()?.type === 'bang') {
        consume();
        const targetSheet = resolveSheetByName(ident);
        const next = peek();
        if (!next || next.type !== 'ident') throw new FormulaError('#REF!');
        const addr = consume().value;
        const coord = parseCellAddress(addr);
        if (!coord) throw new FormulaError('#REF!');
        return evaluateCell(ctx, targetSheet.id, coord.row, coord.col);
      }

      // Local cell reference
      const coord = parseCellAddress(ident);
      if (coord) {
        return evaluateCell(ctx, currentSheet.id, coord.row, coord.col);
      }

      throw new FormulaError('#NAME?');
    }

    throw new FormulaError('#ERROR!');
  }

  const res = parseComparison();
  if (pos < tokens.length) {
    throw new FormulaError('#ERROR!');
  }
  return res;
}

function matchesCriteria(val: EvalValue, criteria: EvalValue): boolean {
  if (criteria === null || criteria === undefined) return val === null || val === '';
  const critStr = String(criteria);
  const opMatch = critStr.match(/^(>=|<=|<>|!=|>|<|=)(.*)$/);
  if (opMatch) {
    const [, op, rhs] = opMatch;
    const rhsNum = rhs !== '' && !Number.isNaN(Number(rhs)) ? Number(rhs) : rhs;
    const cmp = compareValues(val, rhsNum);
    if (op === '=') return cmp === 0;
    if (op === '<>' || op === '!=') return cmp !== 0;
    if (op === '>') return cmp > 0;
    if (op === '>=') return cmp >= 0;
    if (op === '<') return cmp < 0;
    if (op === '<=') return cmp <= 0;
  }
  return compareValues(val, criteria) === 0;
}

export function resolveEffectiveFormat(
  cellFormat?: NumberFormatType,
  colSchema?: ColumnSchema
): NumberFormatType {
  if (cellFormat && cellFormat !== 'general') return cellFormat;
  if (!colSchema) return cellFormat || 'general';
  switch (colSchema.type) {
    case 'number':
      return 'number';
    case 'currency_cny':
      return 'currency_cny';
    case 'currency_usd':
      return 'currency_usd';
    case 'currency_eur':
      return 'currency_eur';
    case 'percent':
      return 'percent';
    case 'progress':
      return 'progress';
    case 'date':
      return 'date';
    case 'boolean':
      return 'boolean';
    case 'text':
    case 'phone':
    case 'email':
    case 'url':
    case 'location':
    case 'barcode':
    case 'auto_number':
      return 'text';
    default:
      return cellFormat || 'general';
  }
}

export function clampDecimals(n: number): number {
  return Math.max(0, Math.min(6, Math.round(n)));
}

export function getDefaultDecimalsForFormat(format: NumberFormatType): number | undefined {
  switch (format) {
    case 'number':
    case 'currency_cny':
    case 'currency_usd':
    case 'currency_eur':
      return 2;
    case 'percent':
      return 1;
    case 'progress':
      return 0;
    default:
      return undefined;
  }
}

export function resolveEffectiveDecimals(
  cellStyle?: CellStyle,
  colSchema?: ColumnSchema,
  effectiveFormat?: NumberFormatType
): number | undefined {
  if (cellStyle?.decimals !== undefined && Number.isFinite(cellStyle.decimals)) {
    return clampDecimals(cellStyle.decimals);
  }
  const cellOverridesFormat = Boolean(
    cellStyle?.numberFormat && cellStyle.numberFormat !== 'general'
  );
  if (
    !cellOverridesFormat &&
    colSchema?.decimals !== undefined &&
    Number.isFinite(colSchema.decimals)
  ) {
    return clampDecimals(colSchema.decimals);
  }
  if (effectiveFormat) {
    return getDefaultDecimalsForFormat(effectiveFormat);
  }
  return undefined;
}

export function inferNumberDecimals(val: EvalValue): number {
  if (typeof val !== 'number' || !Number.isFinite(val)) return 0;
  const rounded = Math.round(val * 1e10) / 1e10;
  const str = String(rounded);
  if (str.includes('e') || str.includes('E')) {
    const fixed = rounded.toFixed(6).replace(/0+$/, '').replace(/\.$/, '');
    const dot = fixed.indexOf('.');
    return dot === -1 ? 0 : Math.min(6, fixed.length - dot - 1);
  }
  const dot = str.indexOf('.');
  return dot === -1 ? 0 : Math.min(6, str.length - dot - 1);
}

export function normalizeInputForColumnType(
  raw: string,
  schema?: ColumnSchema
): string {
  const trimmed = raw.trim();
  if (!schema || trimmed === '' || trimmed.startsWith('=')) return raw;

  switch (schema.type) {
    case 'percent': {
      if (trimmed.endsWith('%')) {
        const num = Number(trimmed.slice(0, -1).replace(/,/g, '').trim());
        if (!Number.isNaN(num)) return String(num / 100);
      }
      return raw;
    }
    case 'progress': {
      if (trimmed.endsWith('%')) {
        const num = Number(trimmed.slice(0, -1).replace(/,/g, '').trim());
        if (!Number.isNaN(num)) return String(num / 100);
      }
      const num = Number(trimmed);
      if (!Number.isNaN(num) && num > 1 && num <= 100) {
        return String(num / 100);
      }
      return raw;
    }
    case 'number':
    case 'currency_cny':
    case 'currency_usd':
    case 'currency_eur': {
      const cleaned = trimmed.replace(/[¥$€,\s]/g, '');
      if (cleaned !== '' && !Number.isNaN(Number(cleaned))) {
        return cleaned;
      }
      return raw;
    }
    case 'date': {
      const match = trimmed.match(/^(\d{4})[\/.](\d{1,2})[\/.](\d{1,2})$/);
      if (match) {
        return `${match[1]}-${match[2].padStart(2, '0')}-${match[3].padStart(2, '0')}`;
      }
      return raw;
    }
    case 'boolean': {
      const up = trimmed.toUpperCase();
      if (['TRUE', '1', 'YES', '是', '✓'].includes(up)) return 'TRUE';
      if (['FALSE', '0', 'NO', '否', '×'].includes(up)) return 'FALSE';
      return raw;
    }
    default:
      return raw;
  }
}

export function validateCellAgainstSchema(
  val: EvalValue,
  raw: string,
  schema?: ColumnSchema
): { valid: boolean; message?: string } {
  if (
    !schema ||
    schema.type === 'general' ||
    schema.type === 'text' ||
    schema.type === 'location' ||
    schema.type === 'barcode' ||
    schema.type === 'auto_number' ||
    schema.type === 'person'
  ) {
    return { valid: true };
  }
  const trimmed = raw.trim();
  if (trimmed === '') {
    return { valid: true };
  }

  if (schema.type === 'formula') {
    if (trimmed.startsWith('=')) return { valid: true };
    return { valid: false, message: '该列为公式字段，请以 = 开头输入公式' };
  }

  if (trimmed.startsWith('=')) {
    return { valid: true };
  }

  switch (schema.type) {
    case 'number':
    case 'currency_cny':
    case 'currency_usd':
    case 'currency_eur':
    case 'percent':
    case 'progress': {
      if (typeof val === 'number' && Number.isFinite(val)) {
        return { valid: true };
      }
      return { valid: false, message: '该列已设定为数值类型，请输入有效数字' };
    }
    case 'date': {
      const str = String(val ?? '').trim();
      if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
        const d = new Date(str + 'T00:00:00');
        if (!Number.isNaN(d.getTime())) return { valid: true };
      }
      return { valid: false, message: '该列已设定为日期类型（格式 YYYY-MM-DD）' };
    }
    case 'boolean': {
      if (typeof val === 'boolean') return { valid: true };
      const up = trimmed.toUpperCase();
      if (up === 'TRUE' || up === 'FALSE') return { valid: true };
      return { valid: false, message: '该列已设定为复选框类型（TRUE / FALSE）' };
    }
    case 'select': {
      const opts = schema.options || [];
      if (opts.length === 0 || opts.includes(trimmed)) return { valid: true };
      return { valid: false, message: `值不在预设选项内（${opts.join(' / ')}）` };
    }
    case 'multi_select': {
      const opts = schema.options || [];
      if (opts.length === 0) return { valid: true };
      const items = trimmed.split(/[,，、]+/).map((s) => s.trim()).filter(Boolean);
      const invalid = items.filter((item) => !opts.includes(item));
      if (invalid.length === 0) return { valid: true };
      return { valid: false, message: `包含未定义选项：${invalid.join('、')}` };
    }
    case 'email': {
      if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmed)) return { valid: true };
      return { valid: false, message: '请输入有效的 Email 邮箱地址' };
    }
    case 'phone': {
      if (/^[+]?[\d\s\-()]{7,20}$/.test(trimmed)) return { valid: true };
      return { valid: false, message: '请输入有效的电话号码' };
    }
    case 'url': {
      if (/^(https?:\/\/|www\.)[^\s]+$/i.test(trimmed) || /^[a-zA-Z0-9-]+\.[a-zA-Z]{2,}(\/.*)?$/.test(trimmed)) {
        return { valid: true };
      }
      return { valid: false, message: '请输入有效的超链接地址（如 https://...）' };
    }
    default:
      return { valid: true };
  }
}

export function formatDisplayValue(
  val: EvalValue,
  format: NumberFormatType = 'general',
  decimals?: number
): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (typeof val === 'string') {
    if (format === 'date') {
      const m = val.trim().match(/^(\d{4})[\/.](\d{1,2})[\/.](\d{1,2})$/);
      if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
    }
    return val;
  }
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return '#NUM!';
    const d =
      decimals !== undefined && Number.isFinite(decimals)
        ? clampDecimals(decimals)
        : undefined;
    switch (format) {
      case 'number': {
        const digits = d ?? 2;
        return val.toLocaleString('zh-CN', {
          minimumFractionDigits: digits,
          maximumFractionDigits: digits,
        });
      }
      case 'currency_cny': {
        const digits = d ?? 2;
        return `¥${val.toLocaleString('zh-CN', {
          minimumFractionDigits: digits,
          maximumFractionDigits: digits,
        })}`;
      }
      case 'currency_usd': {
        const digits = d ?? 2;
        return `$${val.toLocaleString('en-US', {
          minimumFractionDigits: digits,
          maximumFractionDigits: digits,
        })}`;
      }
      case 'currency_eur': {
        const digits = d ?? 2;
        return `€${val.toLocaleString('en-US', {
          minimumFractionDigits: digits,
          maximumFractionDigits: digits,
        })}`;
      }
      case 'percent': {
        const digits = d ?? 1;
        return `${(val * 100).toFixed(digits)}%`;
      }
      case 'progress': {
        const digits = d ?? 0;
        const pct = val > 1 && val <= 100 ? val : val * 100;
        return `${pct.toFixed(digits)}%`;
      }
      case 'date': {
        if (val > 25569 && val < 80000) {
          const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
          return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
        }
        return String(val);
      }
      case 'boolean':
        return val ? 'TRUE' : 'FALSE';
      case 'text':
        return String(val);
      case 'general':
      default: {
        if (d !== undefined) {
          return val.toLocaleString('zh-CN', {
            minimumFractionDigits: d,
            maximumFractionDigits: d,
            useGrouping: false,
          });
        }
        const rounded = Math.round(val * 1e10) / 1e10;
        return String(rounded);
      }
    }
  }
  return String(val);
}

export interface SelectionStats {
  count: number;
  numericCount: number;
  sum: number;
  average: number | null;
  min: number | null;
  max: number | null;
}

export function computeSelectionStats(
  ctx: EvalContext,
  sheetId: string,
  range: SelectionRange | null
): SelectionStats {
  if (!range) {
    return { count: 0, numericCount: 0, sum: 0, average: null, min: null, max: null };
  }
  const { minRow, maxRow, minCol, maxCol } = normalizeRange(range);
  let count = 0;
  let numericCount = 0;
  let sum = 0;
  let min: number | null = null;
  let max: number | null = null;

  // Cap stat calculation on huge full-sheet selections for instant UI responsiveness
  const rowLimit = Math.min(maxRow, minRow + 500);
  const colLimit = Math.min(maxCol, minCol + 50);

  for (let r = minRow; r <= rowLimit; r++) {
    for (let c = minCol; c <= colLimit; c++) {
      const val = evaluateCell(ctx, sheetId, r, c);
      if (val !== null && val !== '') {
        count++;
        if (typeof val === 'number' && Number.isFinite(val)) {
          numericCount++;
          sum += val;
          min = min === null ? val : Math.min(min, val);
          max = max === null ? val : Math.max(max, val);
        }
      }
    }
  }

  return {
    count,
    numericCount,
    sum,
    average: numericCount > 0 ? sum / numericCount : null,
    min,
    max,
  };
}
