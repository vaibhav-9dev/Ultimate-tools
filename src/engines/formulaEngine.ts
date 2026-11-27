import type { SheetData } from '../types/office';

export type CellScalar = string | number | boolean | null;
export type CellResult = CellScalar | CellScalar[][];

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);

export function colIndexToLetter(col: number): string {
  let s = '';
  let n = col;
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

export function letterToColIndex(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function parseCellRef(ref: string): { col: number; row: number } | null {
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref.trim());
  if (!m) return null;
  const col = letterToColIndex(m[1]);
  const row = parseInt(m[2], 10) - 1;
  if (col < 0 || row < 0) return null;
  return { col, row };
}

export function formatCellRef(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

export function dateToExcelSerial(d: Date): number {
  return Math.floor((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - EXCEL_EPOCH) / 86400000);
}

export function excelSerialToDate(serial: number): Date {
  return new Date(EXCEL_EPOCH + serial * 86400000);
}

export function isErrorValue(v: unknown): v is string {
  return typeof v === 'string' && /^#(REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|CYCLE!|ERROR!)$/.test(v);
}

function toNum(v: CellScalar): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') {
    const trimmed = v.trim();
    if (!trimmed) return 0;
    const cleaned = trimmed.replace(/[$,%]/g, '');
    const n = Number(cleaned);
    if (!Number.isNaN(n)) {
      return trimmed.endsWith('%') ? n / 100 : n;
    }
  }
  return null;
}

function toStrictNum(v: CellScalar): number | null {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'string') {
    const t = v.trim();
    if (!t) return null;
    const cleaned = t.replace(/[$,]/g, '');
    if (cleaned.endsWith('%')) {
      const n = Number(cleaned.slice(0, -1));
      return Number.isNaN(n) ? null : n / 100;
    }
    const n = Number(cleaned);
    return Number.isNaN(n) ? null : n;
  }
  return null;
}

function flattenArgs(args: CellResult[]): CellScalar[] {
  const out: CellScalar[] = [];
  for (const a of args) {
    if (Array.isArray(a)) {
      for (const row of a) {
        if (Array.isArray(row)) {
          for (const cell of row) out.push(cell);
        }
      }
    } else {
      out.push(a);
    }
  }
  return out;
}

function toMatrix(arg: CellResult): CellScalar[][] {
  if (Array.isArray(arg)) return arg;
  return [[arg]];
}

function matchCriteria(val: CellScalar, criteria: CellScalar): boolean {
  if (criteria === null) return val === null || val === '';
  const critStr = String(criteria).trim();
  const opMatch = /^(<=|>=|<>|<|>|=)(.*)$/.exec(critStr);
  if (opMatch) {
    const [, op, rhsRaw] = opMatch;
    const rhsNum = Number(rhsRaw);
    const valNum = typeof val === 'number' ? val : Number(val);
    const bothNum = rhsRaw.trim() !== '' && !Number.isNaN(rhsNum) && val !== null && val !== '' && !Number.isNaN(valNum);
    if (bothNum) {
      if (op === '<=') return valNum <= rhsNum;
      if (op === '>=') return valNum >= rhsNum;
      if (op === '<>') return valNum !== rhsNum;
      if (op === '<') return valNum < rhsNum;
      if (op === '>') return valNum > rhsNum;
      if (op === '=') return valNum === rhsNum;
    }
    const lv = String(val ?? '').toLowerCase();
    const rv = rhsRaw.toLowerCase();
    if (op === '<>') return lv !== rv;
    if (op === '=') return lv === rv;
    if (op === '<') return lv < rv;
    if (op === '>') return lv > rv;
    if (op === '<=') return lv <= rv;
    if (op === '>=') return lv >= rv;
  }
  if (critStr.includes('*') || critStr.includes('?')) {
    const escaped = critStr.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
    return new RegExp(`^${escaped}$`, 'i').test(String(val ?? ''));
  }
  if (typeof val === 'number' && !Number.isNaN(Number(critStr)) && critStr !== '') {
    return val === Number(critStr);
  }
  return String(val ?? '').toLowerCase() === critStr.toLowerCase();
}

type Token =
  | { type: 'number'; value: number }
  | { type: 'string'; value: string }
  | { type: 'bool'; value: boolean }
  | { type: 'ident'; value: string }
  | { type: 'sheetRef'; sheet: string; ref: string }
  | { type: 'op'; value: string }
  | { type: 'lparen' }
  | { type: 'rparen' }
  | { type: 'comma' }
  | { type: 'colon' };

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const s = expr.trim();
  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      let str = '';
      i++;
      while (i < s.length) {
        if (s[i] === '"' && s[i + 1] === '"') {
          str += '"';
          i += 2;
        } else if (s[i] === '"') {
          i++;
          break;
        } else {
          str += s[i++];
        }
      }
      tokens.push({ type: 'string', value: str });
      continue;
    }
    if (ch === "'") {
      // Quoted sheet name e.g. 'Q1 Sales'!A1
      let sheet = '';
      i++;
      while (i < s.length && s[i] !== "'") {
        sheet += s[i++];
      }
      i++; // skip closing '
      if (s[i] === '!') {
        i++;
        let ref = '';
        while (i < s.length && /[A-Za-z0-9$:]/.test(s[i])) {
          ref += s[i++];
        }
        tokens.push({ type: 'sheetRef', sheet, ref });
        continue;
      }
    }
    if (/[0-9.]/.test(ch)) {
      let num = '';
      while (i < s.length && /[0-9.eE+-]/.test(s[i])) {
        if ((s[i] === '+' || s[i] === '-') && s[i - 1]?.toLowerCase() !== 'e') break;
        num += s[i++];
      }
      if (s[i] === '%') {
        i++;
        tokens.push({ type: 'number', value: parseFloat(num) / 100 });
      } else {
        tokens.push({ type: 'number', value: parseFloat(num) });
      }
      continue;
    }
    if (ch === '(') {
      tokens.push({ type: 'lparen' });
      i++;
      continue;
    }
    if (ch === ')') {
      tokens.push({ type: 'rparen' });
      i++;
      continue;
    }
    if (ch === ',' || ch === ';') {
      tokens.push({ type: 'comma' });
      i++;
      continue;
    }
    if (ch === ':') {
      tokens.push({ type: 'colon' });
      i++;
      continue;
    }
    const two = s.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') {
      tokens.push({ type: 'op', value: two });
      i += 2;
      continue;
    }
    if ('+-*/^&=<>'.includes(ch)) {
      tokens.push({ type: 'op', value: ch });
      i++;
      continue;
    }
    if (/[A-Za-z_$]/.test(ch)) {
      let ident = '';
      while (i < s.length && /[A-Za-z0-9_$.]/.test(s[i])) {
        ident += s[i++];
      }
      if (s[i] === '!') {
        i++;
        let ref = '';
        while (i < s.length && /[A-Za-z0-9$:]/.test(s[i])) {
          ref += s[i++];
        }
        tokens.push({ type: 'sheetRef', sheet: ident, ref });
        continue;
      }
      const up = ident.toUpperCase();
      if (up === 'TRUE') tokens.push({ type: 'bool', value: true });
      else if (up === 'FALSE') tokens.push({ type: 'bool', value: false });
      else tokens.push({ type: 'ident', value: ident });
      continue;
    }
    i++;
  }
  return tokens;
}

export interface EvaluatedWorkbook {
  values: Record<string, Record<string, CellScalar>>; // sheetId -> cellKey -> display scalar
  spills: Record<string, Record<string, CellScalar>>; // dynamic array spill overlays
  precedents: Record<string, string[]>; // "sheetId!A1" -> ["sheetId!B1", ...]
  dependents: Record<string, string[]>;
  errors: Record<string, string>;
}

export function evaluateWorkbook(
  sheets: SheetData[],
  namedRanges: Record<string, string> = {}
): EvaluatedWorkbook {
  const sheetById = new Map<string, SheetData>();
  const sheetByName = new Map<string, SheetData>();
  for (const s of sheets) {
    sheetById.set(s.id, s);
    sheetByName.set(s.name.toLowerCase(), s);
  }

  const cache = new Map<string, CellResult>();
  const visiting = new Set<string>();
  const precedents: Record<string, string[]> = {};
  const dependents: Record<string, string[]> = {};
  const errors: Record<string, string> = {};

  function addDep(fromKey: string, toKey: string) {
    if (!precedents[fromKey]) precedents[fromKey] = [];
    if (!precedents[fromKey].includes(toKey)) precedents[fromKey].push(toKey);
    if (!dependents[toKey]) dependents[toKey] = [];
    if (!dependents[toKey].includes(fromKey)) dependents[toKey].push(fromKey);
  }

  function resolveRawScalar(raw: string): CellScalar {
    if (raw === '') return null;
    if (raw.toUpperCase() === 'TRUE') return true;
    if (raw.toUpperCase() === 'FALSE') return false;
    const trimmed = raw.trim();
    if (/^-?\d+(\.\d+)?$/.test(trimmed)) return Number(trimmed);
    return raw;
  }

  function getCellScalar(sheet: SheetData, refKey: string, callerFullKey?: string): CellScalar {
    const cleanRef = refKey.replace(/\$/g, '').toUpperCase();
    const fullKey = `${sheet.id}!${cleanRef}`;
    if (callerFullKey) addDep(callerFullKey, fullKey);
    const val = evalCell(sheet, cleanRef);
    if (Array.isArray(val)) return val[0]?.[0] ?? null;
    return val;
  }

  function getRangeMatrix(sheet: SheetData, startRef: string, endRef: string, callerFullKey?: string): CellScalar[][] {
    const p1 = parseCellRef(startRef);
    const p2 = parseCellRef(endRef);
    if (!p1 || !p2) return [['#REF!']];
    const r1 = Math.min(p1.row, p2.row);
    const r2 = Math.max(p1.row, p2.row);
    const c1 = Math.min(p1.col, p2.col);
    const c2 = Math.max(p1.col, p2.col);
    const matrix: CellScalar[][] = [];
    for (let r = r1; r <= r2; r++) {
      const rowArr: CellScalar[] = [];
      for (let c = c1; c <= c2; c++) {
        rowArr.push(getCellScalar(sheet, formatCellRef(r, c), callerFullKey));
      }
      matrix.push(rowArr);
    }
    return matrix;
  }

  function evalCell(sheet: SheetData, refKey: string): CellResult {
    const cleanRef = refKey.replace(/\$/g, '').toUpperCase();
    const fullKey = `${sheet.id}!${cleanRef}`;
    if (cache.has(fullKey)) return cache.get(fullKey)!;
    if (visiting.has(fullKey)) {
      errors[fullKey] = '#CYCLE!';
      return '#CYCLE!';
    }
    const cell = sheet.cells[cleanRef];
    if (!cell || cell.raw === undefined || cell.raw === '') {
      cache.set(fullKey, null);
      return null;
    }
    const raw = cell.raw.trim();
    if (!raw.startsWith('=')) {
      const scalar = resolveRawScalar(cell.raw);
      cache.set(fullKey, scalar);
      return scalar;
    }

    visiting.add(fullKey);
    let res: CellResult = '#ERROR!';
    try {
      res = evalFormulaExpr(raw.slice(1), sheet, fullKey);
    } catch {
      res = '#ERROR!';
    }
    visiting.delete(fullKey);
    if (isErrorValue(res)) errors[fullKey] = res;
    cache.set(fullKey, res);
    return res;
  }

  function evalFormulaExpr(expr: string, currentSheet: SheetData, callerFullKey: string): CellResult {
    const tokens = tokenize(expr);
    let pos = 0;
    const peek = () => tokens[pos];
    const next = () => tokens[pos++];

    function parseComparison(): CellResult {
      let left = parseConcat();
      while (peek()?.type === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes((peek() as { value: string }).value)) {
        const op = (next() as { value: string }).value;
        const right = parseConcat();
        if (isErrorValue(left)) return left;
        if (isErrorValue(right)) return right;
        const lv = Array.isArray(left) ? left[0]?.[0] ?? null : left;
        const rv = Array.isArray(right) ? right[0]?.[0] ?? null : right;
        const ln = typeof lv === 'number' ? lv : Number(lv);
        const rn = typeof rv === 'number' ? rv : Number(rv);
        const useNum = lv !== null && rv !== null && lv !== '' && rv !== '' && !Number.isNaN(ln) && !Number.isNaN(rn);
        const a = useNum ? ln : String(lv ?? '').toLowerCase();
        const b = useNum ? rn : String(rv ?? '').toLowerCase();
        if (op === '=') left = a === b;
        else if (op === '<>') left = a !== b;
        else if (op === '<') left = a < b;
        else if (op === '>') left = a > b;
        else if (op === '<=') left = a <= b;
        else if (op === '>=') left = a >= b;
      }
      return left;
    }

    function parseConcat(): CellResult {
      let left = parseAddSub();
      while (peek()?.type === 'op' && (peek() as { value: string }).value === '&') {
        next();
        const right = parseAddSub();
        if (isErrorValue(left)) return left;
        if (isErrorValue(right)) return right;
        const ls = Array.isArray(left) ? left[0]?.[0] ?? '' : left ?? '';
        const rs = Array.isArray(right) ? right[0]?.[0] ?? '' : right ?? '';
        left = `${ls}${rs}`;
      }
      return left;
    }

    function parseAddSub(): CellResult {
      let left = parseMulDiv();
      while (peek()?.type === 'op' && ['+', '-'].includes((peek() as { value: string }).value)) {
        const op = (next() as { value: string }).value;
        const right = parseMulDiv();
        if (isErrorValue(left)) return left;
        if (isErrorValue(right)) return right;
        const ln = toNum(Array.isArray(left) ? left[0]?.[0] ?? 0 : left);
        const rn = toNum(Array.isArray(right) ? right[0]?.[0] ?? 0 : right);
        if (ln === null || rn === null) return '#VALUE!';
        left = op === '+' ? ln + rn : ln - rn;
      }
      return left;
    }

    function parseMulDiv(): CellResult {
      let left = parsePower();
      while (peek()?.type === 'op' && ['*', '/'].includes((peek() as { value: string }).value)) {
        const op = (next() as { value: string }).value;
        const right = parsePower();
        if (isErrorValue(left)) return left;
        if (isErrorValue(right)) return right;
        const ln = toNum(Array.isArray(left) ? left[0]?.[0] ?? 0 : left);
        const rn = toNum(Array.isArray(right) ? right[0]?.[0] ?? 0 : right);
        if (ln === null || rn === null) return '#VALUE!';
        if (op === '/' && rn === 0) return '#DIV/0!';
        left = op === '*' ? ln * rn : ln / rn;
      }
      return left;
    }

    function parsePower(): CellResult {
      let left = parseUnary();
      if (peek()?.type === 'op' && (peek() as { value: string }).value === '^') {
        next();
        const right = parsePower();
        if (isErrorValue(left)) return left;
        if (isErrorValue(right)) return right;
        const ln = toNum(Array.isArray(left) ? left[0]?.[0] ?? 0 : left);
        const rn = toNum(Array.isArray(right) ? right[0]?.[0] ?? 0 : right);
        if (ln === null || rn === null) return '#VALUE!';
        left = Math.pow(ln, rn);
      }
      return left;
    }

    function parseUnary(): CellResult {
      if (peek()?.type === 'op' && ['+', '-'].includes((peek() as { value: string }).value)) {
        const op = (next() as { value: string }).value;
        const val = parseUnary();
        if (isErrorValue(val)) return val;
        const n = toNum(Array.isArray(val) ? val[0]?.[0] ?? 0 : val);
        if (n === null) return '#VALUE!';
        return op === '-' ? -n : n;
      }
      return parsePrimary();
    }

    function parsePrimary(): CellResult {
      const tok = peek();
      if (!tok) return null;
      if (tok.type === 'number') {
        next();
        return tok.value;
      }
      if (tok.type === 'string') {
        next();
        return tok.value;
      }
      if (tok.type === 'bool') {
        next();
        return tok.value;
      }
      if (tok.type === 'lparen') {
        next();
        const val = parseComparison();
        if (peek()?.type === 'rparen') next();
        return val;
      }
      if (tok.type === 'sheetRef') {
        next();
        const targetSheet = sheetByName.get(tok.sheet.toLowerCase());
        if (!targetSheet) return '#REF!';
        if (tok.ref.includes(':')) {
          const [a, b] = tok.ref.split(':');
          return getRangeMatrix(targetSheet, a, b, callerFullKey);
        }
        return getCellScalar(targetSheet, tok.ref, callerFullKey);
      }
      if (tok.type === 'ident') {
        next();
        // Function call
        if (peek()?.type === 'lparen') {
          next();
          const args: CellResult[] = [];
          if (peek()?.type !== 'rparen') {
            args.push(parseComparison());
            while (peek()?.type === 'comma') {
              next();
              args.push(parseComparison());
            }
          }
          if (peek()?.type === 'rparen') next();
          return callFunction(tok.value.toUpperCase(), args);
        }
        // Range e.g. A1:B5
        if (peek()?.type === 'colon') {
          next();
          const endTok = peek();
          if (endTok?.type === 'ident') {
            next();
            return getRangeMatrix(currentSheet, tok.value, endTok.value, callerFullKey);
          }
          return '#REF!';
        }
        // Named range
        const nr = namedRanges[tok.value] || namedRanges[tok.value.toUpperCase()];
        if (nr) {
          if (nr.includes('!')) {
            const [sName, rng] = nr.split('!');
            const targetSheet = sheetByName.get(sName.replace(/'/g, '').toLowerCase()) || currentSheet;
            if (rng.includes(':')) {
              const [a, b] = rng.split(':');
              return getRangeMatrix(targetSheet, a, b, callerFullKey);
            }
            return getCellScalar(targetSheet, rng, callerFullKey);
          }
          if (nr.includes(':')) {
            const [a, b] = nr.split(':');
            return getRangeMatrix(currentSheet, a, b, callerFullKey);
          }
          return getCellScalar(currentSheet, nr, callerFullKey);
        }
        // Single cell ref
        if (parseCellRef(tok.value)) {
          return getCellScalar(currentSheet, tok.value, callerFullKey);
        }
        return '#NAME?';
      }
      next();
      return '#ERROR!';
    }

    return parseComparison();
  }

  function callFunction(name: string, args: CellResult[]): CellResult {
    const scalar = (idx: number, def: CellScalar = null): CellScalar => {
      const a = args[idx];
      if (a === undefined) return def;
      return Array.isArray(a) ? a[0]?.[0] ?? def : a;
    };

    const numList = (arr: CellResult[]): number[] => {
      const nums: number[] = [];
      for (const v of flattenArgs(arr)) {
        const n = toStrictNum(v);
        if (n !== null) nums.push(n);
      }
      return nums;
    };

    // Check error propagation except IFERROR / IFNA
    if (name !== 'IFERROR' && name !== 'IFNA') {
      for (const v of flattenArgs(args)) {
        if (isErrorValue(v)) return v;
      }
    }

    switch (name) {
      case 'SUM':
        return numList(args).reduce((a, b) => a + b, 0);
      case 'AVERAGE': {
        const ns = numList(args);
        return ns.length ? ns.reduce((a, b) => a + b, 0) / ns.length : '#DIV/0!';
      }
      case 'COUNT':
        return numList(args).length;
      case 'COUNTA':
        return flattenArgs(args).filter((v) => v !== null && v !== '').length;
      case 'COUNTBLANK':
        return flattenArgs(args).filter((v) => v === null || v === '').length;
      case 'MAX': {
        const ns = numList(args);
        return ns.length ? Math.max(...ns) : 0;
      }
      case 'MIN': {
        const ns = numList(args);
        return ns.length ? Math.min(...ns) : 0;
      }
      case 'MEDIAN': {
        const ns = numList(args).sort((a, b) => a - b);
        if (!ns.length) return '#NUM!';
        const mid = Math.floor(ns.length / 2);
        return ns.length % 2 !== 0 ? ns[mid] : (ns[mid - 1] + ns[mid]) / 2;
      }
      case 'STDEV':
      case 'STDEV.S': {
        const ns = numList(args);
        if (ns.length < 2) return '#DIV/0!';
        const mean = ns.reduce((a, b) => a + b, 0) / ns.length;
        const v = ns.reduce((s, x) => s + (x - mean) ** 2, 0) / (ns.length - 1);
        return Math.sqrt(v);
      }
      case 'VAR':
      case 'VAR.S': {
        const ns = numList(args);
        if (ns.length < 2) return '#DIV/0!';
        const mean = ns.reduce((a, b) => a + b, 0) / ns.length;
        return ns.reduce((s, x) => s + (x - mean) ** 2, 0) / (ns.length - 1);
      }
      case 'SUMPRODUCT': {
        const mats = args.map(toMatrix);
        const rows = mats[0]?.length || 0;
        const cols = mats[0]?.[0]?.length || 0;
        let total = 0;
        for (let r = 0; r < rows; r++) {
          for (let c = 0; c < cols; c++) {
            let prod = 1;
            for (const m of mats) {
              const n = toNum(m[r]?.[c] ?? 0) ?? 0;
              prod *= n;
            }
            total += prod;
          }
        }
        return total;
      }
      case 'ABS': {
        const n = toNum(scalar(0, 0));
        return n === null ? '#VALUE!' : Math.abs(n);
      }
      case 'SQRT': {
        const n = toNum(scalar(0, 0));
        return n === null || n < 0 ? '#NUM!' : Math.sqrt(n);
      }
      case 'POWER': {
        const a = toNum(scalar(0, 0));
        const b = toNum(scalar(1, 1));
        return a === null || b === null ? '#VALUE!' : Math.pow(a, b);
      }
      case 'MOD': {
        const a = toNum(scalar(0, 0));
        const b = toNum(scalar(1, 1));
        if (a === null || b === null) return '#VALUE!';
        if (b === 0) return '#DIV/0!';
        return a % b;
      }
      case 'INT': {
        const n = toNum(scalar(0, 0));
        return n === null ? '#VALUE!' : Math.floor(n);
      }
      case 'ROUND': {
        const n = toNum(scalar(0, 0));
        const d = toNum(scalar(1, 0)) ?? 0;
        if (n === null) return '#VALUE!';
        const f = Math.pow(10, d);
        return Math.round(n * f) / f;
      }
      case 'ROUNDUP': {
        const n = toNum(scalar(0, 0));
        const d = toNum(scalar(1, 0)) ?? 0;
        if (n === null) return '#VALUE!';
        const f = Math.pow(10, d);
        return (n >= 0 ? Math.ceil(n * f) : Math.floor(n * f)) / f;
      }
      case 'ROUNDDOWN': {
        const n = toNum(scalar(0, 0));
        const d = toNum(scalar(1, 0)) ?? 0;
        if (n === null) return '#VALUE!';
        const f = Math.pow(10, d);
        return Math.trunc(n * f) / f;
      }
      case 'IF': {
        const cond = Boolean(scalar(0, false));
        return cond ? (args[1] ?? true) : (args[2] ?? false);
      }
      case 'IFS': {
        for (let i = 0; i < args.length - 1; i += 2) {
          if (Boolean(scalar(i, false))) return args[i + 1] ?? null;
        }
        return '#N/A';
      }
      case 'AND':
        return flattenArgs(args).every((v) => Boolean(v));
      case 'OR':
        return flattenArgs(args).some((v) => Boolean(v));
      case 'NOT':
        return !Boolean(scalar(0, false));
      case 'XOR': {
        const trues = flattenArgs(args).filter((v) => Boolean(v)).length;
        return trues % 2 === 1;
      }
      case 'IFERROR': {
        const v = scalar(0, null);
        return isErrorValue(v) ? (args[1] ?? '') : (args[0] ?? null);
      }
      case 'IFNA': {
        const v = scalar(0, null);
        return v === '#N/A' ? (args[1] ?? '') : (args[0] ?? null);
      }
      case 'COUNTIF': {
        const range = flattenArgs([args[0] ?? []]);
        const crit = scalar(1, '');
        return range.filter((v) => matchCriteria(v, crit)).length;
      }
      case 'COUNTIFS': {
        let count = 0;
        const first = flattenArgs([args[0] ?? []]);
        for (let idx = 0; idx < first.length; idx++) {
          let ok = true;
          for (let p = 0; p + 1 < args.length; p += 2) {
            const arr = flattenArgs([args[p] ?? []]);
            const crit = scalar(p + 1, '');
            if (!matchCriteria(arr[idx] ?? null, crit)) {
              ok = false;
              break;
            }
          }
          if (ok) count++;
        }
        return count;
      }
      case 'SUMIF': {
        const range = flattenArgs([args[0] ?? []]);
        const crit = scalar(1, '');
        const sumRange = args[2] !== undefined ? flattenArgs([args[2]]) : range;
        let total = 0;
        for (let i = 0; i < range.length; i++) {
          if (matchCriteria(range[i], crit)) {
            total += toStrictNum(sumRange[i] ?? 0) ?? 0;
          }
        }
        return total;
      }
      case 'SUMIFS': {
        const sumRange = flattenArgs([args[0] ?? []]);
        let total = 0;
        for (let idx = 0; idx < sumRange.length; idx++) {
          let ok = true;
          for (let p = 1; p + 1 < args.length; p += 2) {
            const critArr = flattenArgs([args[p] ?? []]);
            const crit = scalar(p + 1, '');
            if (!matchCriteria(critArr[idx] ?? null, crit)) {
              ok = false;
              break;
            }
          }
          if (ok) total += toStrictNum(sumRange[idx] ?? 0) ?? 0;
        }
        return total;
      }
      case 'AVERAGEIF': {
        const range = flattenArgs([args[0] ?? []]);
        const crit = scalar(1, '');
        const avgRange = args[2] !== undefined ? flattenArgs([args[2]]) : range;
        let total = 0;
        let cnt = 0;
        for (let i = 0; i < range.length; i++) {
          if (matchCriteria(range[i], crit)) {
            const n = toStrictNum(avgRange[i] ?? null);
            if (n !== null) {
              total += n;
              cnt++;
            }
          }
        }
        return cnt ? total / cnt : '#DIV/0!';
      }
      case 'VLOOKUP': {
        const lookup = scalar(0, null);
        const mat = toMatrix(args[1] ?? [[]]);
        const colIdx = (toNum(scalar(2, 1)) ?? 1) - 1;
        const approx = args[3] !== undefined ? Boolean(scalar(3, true)) : true;
        if (colIdx < 0 || colIdx >= (mat[0]?.length || 0)) return '#REF!';
        if (!approx) {
          for (const row of mat) {
            if (String(row[0] ?? '').toLowerCase() === String(lookup ?? '').toLowerCase()) {
              return row[colIdx] ?? null;
            }
          }
          return '#N/A';
        }
        let best: CellScalar = '#N/A';
        for (const row of mat) {
          if (row[0] !== null && Number(row[0]) <= Number(lookup)) {
            best = row[colIdx] ?? null;
          }
        }
        return best;
      }
      case 'HLOOKUP': {
        const lookup = scalar(0, null);
        const mat = toMatrix(args[1] ?? [[]]);
        const rowIdx = (toNum(scalar(2, 1)) ?? 1) - 1;
        const approx = args[3] !== undefined ? Boolean(scalar(3, true)) : true;
        if (rowIdx < 0 || rowIdx >= mat.length) return '#REF!';
        const firstRow = mat[0] || [];
        if (!approx) {
          const idx = firstRow.findIndex((c) => String(c ?? '').toLowerCase() === String(lookup ?? '').toLowerCase());
          return idx >= 0 ? (mat[rowIdx]?.[idx] ?? null) : '#N/A';
        }
        let bestIdx = -1;
        for (let c = 0; c < firstRow.length; c++) {
          if (Number(firstRow[c]) <= Number(lookup)) bestIdx = c;
        }
        return bestIdx >= 0 ? (mat[rowIdx]?.[bestIdx] ?? null) : '#N/A';
      }
      case 'XLOOKUP': {
        const lookup = scalar(0, null);
        const lookupArr = flattenArgs([args[1] ?? []]);
        const returnArr = flattenArgs([args[2] ?? []]);
        const notFound = args[3] !== undefined ? scalar(3, '#N/A') : '#N/A';
        const idx = lookupArr.findIndex((c) => String(c ?? '').toLowerCase() === String(lookup ?? '').toLowerCase());
        return idx >= 0 ? (returnArr[idx] ?? null) : notFound;
      }
      case 'INDEX': {
        const mat = toMatrix(args[0] ?? [[]]);
        const r = (toNum(scalar(1, 1)) ?? 1) - 1;
        const c = args[2] !== undefined ? (toNum(scalar(2, 1)) ?? 1) - 1 : 0;
        if (r < 0 || r >= mat.length || c < 0 || c >= (mat[r]?.length || 0)) return '#REF!';
        return mat[r][c] ?? null;
      }
      case 'MATCH':
      case 'XMATCH': {
        const lookup = scalar(0, null);
        const arr = flattenArgs([args[1] ?? []]);
        const matchType = args[2] !== undefined ? (toNum(scalar(2, name === 'XMATCH' ? 0 : 1)) ?? 0) : (name === 'XMATCH' ? 0 : 1);
        if (matchType === 0) {
          const idx = arr.findIndex((v) => matchCriteria(v, lookup));
          return idx >= 0 ? idx + 1 : '#N/A';
        }
        const idx = arr.findIndex((v) => String(v ?? '').toLowerCase() === String(lookup ?? '').toLowerCase());
        return idx >= 0 ? idx + 1 : '#N/A';
      }
      case 'CONCAT':
      case 'CONCATENATE':
        return flattenArgs(args).map((v) => String(v ?? '')).join('');
      case 'TEXTJOIN': {
        const delim = String(scalar(0, '') ?? '');
        const ignoreEmpty = Boolean(scalar(1, true));
        const items = flattenArgs(args.slice(2)).map((v) => (v === null ? '' : String(v)));
        return (ignoreEmpty ? items.filter((s) => s !== '') : items).join(delim);
      }
      case 'LEFT': {
        const s = String(scalar(0, '') ?? '');
        const n = toNum(scalar(1, 1)) ?? 1;
        return s.slice(0, Math.max(0, n));
      }
      case 'RIGHT': {
        const s = String(scalar(0, '') ?? '');
        const n = toNum(scalar(1, 1)) ?? 1;
        return n <= 0 ? '' : s.slice(-n);
      }
      case 'MID': {
        const s = String(scalar(0, '') ?? '');
        const start = (toNum(scalar(1, 1)) ?? 1) - 1;
        const len = toNum(scalar(2, 1)) ?? 1;
        return s.slice(Math.max(0, start), Math.max(0, start) + Math.max(0, len));
      }
      case 'LEN':
        return String(scalar(0, '') ?? '').length;
      case 'TRIM':
        return String(scalar(0, '') ?? '').trim().replace(/\s+/g, ' ');
      case 'UPPER':
        return String(scalar(0, '') ?? '').toUpperCase();
      case 'LOWER':
        return String(scalar(0, '') ?? '').toLowerCase();
      case 'PROPER':
        return String(scalar(0, '') ?? '').replace(/\w\S*/g, (w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
      case 'FIND': {
        const needle = String(scalar(0, '') ?? '');
        const hay = String(scalar(1, '') ?? '');
        const start = (toNum(scalar(2, 1)) ?? 1) - 1;
        const idx = hay.indexOf(needle, Math.max(0, start));
        return idx >= 0 ? idx + 1 : '#VALUE!';
      }
      case 'SUBSTITUTE': {
        const text = String(scalar(0, '') ?? '');
        const oldT = String(scalar(1, '') ?? '');
        const newT = String(scalar(2, '') ?? '');
        return oldT ? text.split(oldT).join(newT) : text;
      }
      case 'TEXT': {
        const val = scalar(0, '');
        const fmt = String(scalar(1, '') ?? '');
        const n = toStrictNum(val);
        if (n !== null) {
          if (fmt.includes('%')) return `${(n * 100).toFixed(fmt.includes('.0') ? 1 : 0)}%`;
          if (fmt.includes('$')) return `$${n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
          if (fmt.includes('0.00')) return n.toFixed(2);
        }
        return String(val ?? '');
      }
      case 'TODAY':
        return dateToExcelSerial(new Date());
      case 'NOW': {
        const d = new Date();
        return dateToExcelSerial(d) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400;
      }
      case 'DATE': {
        const y = toNum(scalar(0, 2026)) ?? 2026;
        const m = (toNum(scalar(1, 1)) ?? 1) - 1;
        const d = toNum(scalar(2, 1)) ?? 1;
        return dateToExcelSerial(new Date(y, m, d));
      }
      case 'YEAR': {
        const s = toNum(scalar(0, 0)) ?? 0;
        return excelSerialToDate(s).getUTCFullYear();
      }
      case 'MONTH': {
        const s = toNum(scalar(0, 0)) ?? 0;
        return excelSerialToDate(s).getUTCMonth() + 1;
      }
      case 'DAY': {
        const s = toNum(scalar(0, 0)) ?? 0;
        return excelSerialToDate(s).getUTCDate();
      }
      case 'EOMONTH': {
        const s = toNum(scalar(0, 0)) ?? 0;
        const months = toNum(scalar(1, 0)) ?? 0;
        const dt = excelSerialToDate(s);
        const res = new Date(Date.UTC(dt.getUTCFullYear(), dt.getUTCMonth() + months + 1, 0));
        return Math.floor((res.getTime() - EXCEL_EPOCH) / 86400000);
      }
      case 'NETWORKDAYS': {
        const start = toNum(scalar(0, 0)) ?? 0;
        const end = toNum(scalar(1, 0)) ?? 0;
        const dir = end >= start ? 1 : -1;
        let count = 0;
        for (let d = start; dir > 0 ? d <= end : d >= end; d += dir) {
          const day = excelSerialToDate(d).getUTCDay();
          if (day !== 0 && day !== 6) count += dir;
        }
        return count;
      }
      case 'PMT': {
        const rate = toNum(scalar(0, 0)) ?? 0;
        const nper = toNum(scalar(1, 1)) ?? 1;
        const pv = toNum(scalar(2, 0)) ?? 0;
        const fv = toNum(scalar(3, 0)) ?? 0;
        if (rate === 0) return -(pv + fv) / nper;
        const pvif = Math.pow(1 + rate, nper);
        return (-rate * (pv * pvif + fv)) / (pvif - 1);
      }
      case 'FV': {
        const rate = toNum(scalar(0, 0)) ?? 0;
        const nper = toNum(scalar(1, 1)) ?? 1;
        const pmt = toNum(scalar(2, 0)) ?? 0;
        const pv = toNum(scalar(3, 0)) ?? 0;
        if (rate === 0) return -(pv + pmt * nper);
        return -(pv * Math.pow(1 + rate, nper) + pmt * ((Math.pow(1 + rate, nper) - 1) / rate));
      }
      case 'PV': {
        const rate = toNum(scalar(0, 0)) ?? 0;
        const nper = toNum(scalar(1, 1)) ?? 1;
        const pmt = toNum(scalar(2, 0)) ?? 0;
        const fv = toNum(scalar(3, 0)) ?? 0;
        if (rate === 0) return -(fv + pmt * nper);
        return -(fv + pmt * ((Math.pow(1 + rate, nper) - 1) / rate)) / Math.pow(1 + rate, nper);
      }
      case 'NPV': {
        const rate = toNum(scalar(0, 0)) ?? 0;
        const vals = numList(args.slice(1));
        return vals.reduce((acc, val, idx) => acc + val / Math.pow(1 + rate, idx + 1), 0);
      }
      case 'UNIQUE': {
        const mat = toMatrix(args[0] ?? [[]]);
        const seen = new Set<string>();
        const out: CellScalar[][] = [];
        for (const row of mat) {
          const key = JSON.stringify(row);
          if (!seen.has(key)) {
            seen.add(key);
            out.push(row);
          }
        }
        return out.length ? out : [['']];
      }
      case 'SORT': {
        const mat = toMatrix(args[0] ?? [[]]).map((r) => [...r]);
        const sortIdx = (toNum(scalar(1, 1)) ?? 1) - 1;
        const order = toNum(scalar(2, 1)) ?? 1;
        mat.sort((a, b) => {
          const av = a[sortIdx] ?? '';
          const bv = b[sortIdx] ?? '';
          if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * order;
          return String(av).localeCompare(String(bv)) * order;
        });
        return mat;
      }
      case 'FILTER': {
        const mat = toMatrix(args[0] ?? [[]]);
        const include = flattenArgs([args[1] ?? []]);
        const ifEmpty = args[2] !== undefined ? scalar(2, '#CALC!') : '#CALC!';
        const out = mat.filter((_, idx) => Boolean(include[idx]));
        return out.length ? out : [[ifEmpty]];
      }
      case 'SEQUENCE': {
        const rows = Math.min(200, Math.max(1, toNum(scalar(0, 1)) ?? 1));
        const cols = Math.min(26, Math.max(1, toNum(scalar(1, 1)) ?? 1));
        let cur = toNum(scalar(2, 1)) ?? 1;
        const step = toNum(scalar(3, 1)) ?? 1;
        const out: CellScalar[][] = [];
        for (let r = 0; r < rows; r++) {
          const rowArr: CellScalar[] = [];
          for (let c = 0; c < cols; c++) {
            rowArr.push(cur);
            cur += step;
          }
          out.push(rowArr);
        }
        return out;
      }
      case 'TRANSPOSE': {
        const mat = toMatrix(args[0] ?? [[]]);
        const rows = mat.length;
        const cols = mat[0]?.length || 0;
        const out: CellScalar[][] = [];
        for (let c = 0; c < cols; c++) {
          const rowArr: CellScalar[] = [];
          for (let r = 0; r < rows; r++) {
            rowArr.push(mat[r]?.[c] ?? null);
          }
          out.push(rowArr);
        }
        return out;
      }
      default:
        return '#NAME?';
    }
  }

  const values: Record<string, Record<string, CellScalar>> = {};
  const spills: Record<string, Record<string, CellScalar>> = {};

  for (const sheet of sheets) {
    values[sheet.id] = {};
    spills[sheet.id] = {};
    for (const refKey of Object.keys(sheet.cells)) {
      const res = evalCell(sheet, refKey);
      if (Array.isArray(res)) {
        values[sheet.id][refKey] = res[0]?.[0] ?? null;
        const base = parseCellRef(refKey);
        if (base) {
          for (let dr = 0; dr < res.length; dr++) {
            for (let dc = 0; dc < (res[dr]?.length || 0); dc++) {
              if (dr === 0 && dc === 0) continue;
              const targetRef = formatCellRef(base.row + dr, base.col + dc);
              if (!sheet.cells[targetRef]?.raw) {
                spills[sheet.id][targetRef] = res[dr][dc];
              }
            }
          }
        }
      } else {
        values[sheet.id][refKey] = res;
      }
    }
  }

  return { values, spills, precedents, dependents, errors };
}

export function formatCellDisplay(val: CellScalar, style?: SheetData['cells'][string]['style']): string {
  if (val === null || val === undefined) return '';
  if (isErrorValue(val)) return val;
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (typeof val === 'number') {
    const fmt = style?.numberFormat || 'general';
    const dec = style?.decimals ?? 2;
    if (fmt === 'currency') {
      return val.toLocaleString('en-US', { style: 'currency', currency: 'USD', minimumFractionDigits: dec, maximumFractionDigits: dec });
    }
    if (fmt === 'percent') {
      return `${(val * 100).toFixed(style?.decimals ?? 1)}%`;
    }
    if (fmt === 'number') {
      return val.toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec });
    }
    if (fmt === 'date') {
      const dt = excelSerialToDate(val);
      return Number.isNaN(dt.getTime()) ? String(val) : dt.toISOString().slice(0, 10);
    }
    // General numeric rounding of floating point dust
    const rounded = Math.round(val * 1e10) / 1e10;
    return String(rounded);
  }
  return String(val);
}

export const SUPPORTED_FUNCTIONS: { name: string; syntax: string; desc: string }[] = [
  { name: 'SUM', syntax: 'SUM(number1, [number2], ...)', desc: 'Adds all numbers in a range of cells.' },
  { name: 'AVERAGE', syntax: 'AVERAGE(number1, [number2], ...)', desc: 'Returns the arithmetic mean of arguments.' },
  { name: 'COUNT', syntax: 'COUNT(value1, ...)', desc: 'Counts cells that contain numbers.' },
  { name: 'COUNTA', syntax: 'COUNTA(value1, ...)', desc: 'Counts non-empty cells.' },
  { name: 'COUNTIF', syntax: 'COUNTIF(range, criteria)', desc: 'Counts cells meeting a condition.' },
  { name: 'COUNTIFS', syntax: 'COUNTIFS(range1, criteria1, ...)', desc: 'Counts cells matching multiple conditions.' },
  { name: 'SUMIF', syntax: 'SUMIF(range, criteria, [sum_range])', desc: 'Sums cells matching a single condition.' },
  { name: 'SUMIFS', syntax: 'SUMIFS(sum_range, range1, criteria1, ...)', desc: 'Sums cells matching multiple criteria.' },
  { name: 'IF', syntax: 'IF(logical_test, value_if_true, [value_if_false])', desc: 'Returns one value if true, another if false.' },
  { name: 'IFS', syntax: 'IFS(test1, val1, test2, val2, ...)', desc: 'Evaluates multiple conditions in order.' },
  { name: 'AND', syntax: 'AND(logical1, logical2, ...)', desc: 'TRUE if all arguments are TRUE.' },
  { name: 'OR', syntax: 'OR(logical1, logical2, ...)', desc: 'TRUE if any argument is TRUE.' },
  { name: 'NOT', syntax: 'NOT(logical)', desc: 'Reverses the logic of its argument.' },
  { name: 'IFERROR', syntax: 'IFERROR(value, value_if_error)', desc: 'Returns fallback value if formula evaluates to an error.' },
  { name: 'VLOOKUP', syntax: 'VLOOKUP(lookup, table_array, col_index, [approx])', desc: 'Vertical lookup in the leftmost column.' },
  { name: 'HLOOKUP', syntax: 'HLOOKUP(lookup, table_array, row_index, [approx])', desc: 'Horizontal lookup in the top row.' },
  { name: 'XLOOKUP', syntax: 'XLOOKUP(lookup, lookup_array, return_array, [not_found])', desc: 'Modern bidirectional lookup.' },
  { name: 'INDEX', syntax: 'INDEX(array, row_num, [col_num])', desc: 'Returns value at row and column intersection.' },
  { name: 'MATCH', syntax: 'MATCH(lookup, array, [match_type])', desc: 'Returns relative position of a matching item.' },
  { name: 'XMATCH', syntax: 'XMATCH(lookup, array, [match_mode])', desc: 'Exact-default position lookup.' },
  { name: 'CONCAT', syntax: 'CONCAT(text1, text2, ...)', desc: 'Joins multiple text strings or ranges.' },
  { name: 'TEXTJOIN', syntax: 'TEXTJOIN(delimiter, ignore_empty, text1, ...)', desc: 'Joins text with delimiter.' },
  { name: 'LEFT', syntax: 'LEFT(text, [num_chars])', desc: 'Extracts leftmost characters.' },
  { name: 'RIGHT', syntax: 'RIGHT(text, [num_chars])', desc: 'Extracts rightmost characters.' },
  { name: 'MID', syntax: 'MID(text, start_num, num_chars)', desc: 'Extracts substring from middle.' },
  { name: 'LEN', syntax: 'LEN(text)', desc: 'Returns character length.' },
  { name: 'TRIM', syntax: 'TRIM(text)', desc: 'Removes extra spaces.' },
  { name: 'UPPER', syntax: 'UPPER(text)', desc: 'Converts text to uppercase.' },
  { name: 'LOWER', syntax: 'LOWER(text)', desc: 'Converts text to lowercase.' },
  { name: 'PROPER', syntax: 'PROPER(text)', desc: 'Capitalizes each word.' },
  { name: 'ROUND', syntax: 'ROUND(number, num_digits)', desc: 'Rounds to specified digits.' },
  { name: 'ROUNDUP', syntax: 'ROUNDUP(number, num_digits)', desc: 'Rounds away from zero.' },
  { name: 'ROUNDDOWN', syntax: 'ROUNDDOWN(number, num_digits)', desc: 'Rounds toward zero.' },
  { name: 'ABS', syntax: 'ABS(number)', desc: 'Returns absolute value.' },
  { name: 'MAX', syntax: 'MAX(number1, ...)', desc: 'Returns largest value.' },
  { name: 'MIN', syntax: 'MIN(number1, ...)', desc: 'Returns smallest value.' },
  { name: 'MEDIAN', syntax: 'MEDIAN(number1, ...)', desc: 'Returns statistical median.' },
  { name: 'STDEV', syntax: 'STDEV(number1, ...)', desc: 'Sample standard deviation.' },
  { name: 'VAR', syntax: 'VAR(number1, ...)', desc: 'Sample variance.' },
  { name: 'TODAY', syntax: 'TODAY()', desc: 'Current date serial.' },
  { name: 'NOW', syntax: 'NOW()', desc: 'Current date and time serial.' },
  { name: 'DATE', syntax: 'DATE(year, month, day)', desc: 'Creates date serial.' },
  { name: 'YEAR', syntax: 'YEAR(serial)', desc: 'Extracts year.' },
  { name: 'MONTH', syntax: 'MONTH(serial)', desc: 'Extracts month (1-12).' },
  { name: 'DAY', syntax: 'DAY(serial)', desc: 'Extracts day of month.' },
  { name: 'EOMONTH', syntax: 'EOMONTH(start_date, months)', desc: 'Last day of month offset.' },
  { name: 'NETWORKDAYS', syntax: 'NETWORKDAYS(start_date, end_date)', desc: 'Counts working weekdays.' },
  { name: 'PMT', syntax: 'PMT(rate, nper, pv, [fv])', desc: 'Periodic loan payment.' },
  { name: 'FV', syntax: 'FV(rate, nper, pmt, [pv])', desc: 'Future value of investment.' },
  { name: 'PV', syntax: 'PV(rate, nper, pmt, [fv])', desc: 'Present value of investment.' },
  { name: 'UNIQUE', syntax: 'UNIQUE(array)', desc: 'Dynamic array of unique rows.' },
  { name: 'SORT', syntax: 'SORT(array, [sort_index], [order])', desc: 'Dynamic array sorted by column.' },
  { name: 'FILTER', syntax: 'FILTER(array, include, [if_empty])', desc: 'Dynamic array filtered by condition.' },
  { name: 'SEQUENCE', syntax: 'SEQUENCE(rows, [cols], [start], [step])', desc: 'Generates sequential number array.' },
];
