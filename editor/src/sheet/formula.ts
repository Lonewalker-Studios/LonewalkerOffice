import * as FX from '@formulajs/formulajs';
import { SSF } from 'xlsx';
import type { Cell, CellStyle, Scalar, SheetData } from '../types';

/* ---------- references ---------- */
export const MAXR = 1048576, MAXC = 16384;
export function colName(c: number): string {
  let s = '';
  for (c++; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}
export const colIndex = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
export const a1 = (r: number, c: number) => colName(c) + (r + 1);
export function parseA1(s: string): { r: number; c: number } | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(s);
  return m ? { r: +m[2] - 1, c: colIndex(m[1]) } : null;
}
export function parseRange(s: string): { r1: number; c1: number; r2: number; c2: number } | null {
  const [a, b] = s.split(':').map(parseA1);
  return a ? { r1: a.r, c1: a.c, r2: (b ?? a).r, c2: (b ?? a).c } : null;
}

/* ---------- parsing ---------- */
export class FErr { constructor(public code: string) {} toString() { return this.code; } }
interface Ref { r: number; c: number; ar: boolean; ac: boolean }
type Ast =
  | { t: 'lit'; v: Scalar | FErr }
  | { t: 'ref'; sheet?: string; a: Ref; b?: Ref }
  | { t: 'name'; n: string }
  | { t: 'fn'; n: string; args: Ast[] }
  | { t: 'un'; op: string; x: Ast }
  | { t: 'bin'; op: string; l: Ast; r: Ast }
  | { t: 'arr'; rows: Ast[][] };
interface Tok { k: 'num' | 'str' | 'err' | 'ref' | 'id' | 'op' | 'ws'; s: string; sheet?: string }

const SHEET = `(?:'(?:[^']|'')+'|[A-Za-z_\\u0080-\\uffff][\\w.\\u0080-\\uffff]*)!`;
const CELL = `\\$?[A-Za-z]{1,3}\\$?\\d{1,7}`;
const RE = new RegExp(
  [`(\\s+)`, `("(?:[^"]|"")*")`, `(#(?:REF!|N/A|VALUE!|DIV/0!|NAME\\?|NUM!|NULL!))`,
    `((?:${SHEET})?(?:${CELL}(?::${CELL})?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?\\d+:\\$?\\d+)(?![\\w(.!]))`,
    `((?:\\d+\\.?\\d*|\\.\\d+)(?:[eE][+-]?\\d+)?)`, `((?:${SHEET})?[A-Za-z_\\\\\\u0080-\\uffff][\\w.\\u0080-\\uffff]*)`, `(<=|>=|<>|[-+*/^&=<>%(),;:{}])`].join('|'), 'y');

export function tokenize(f: string): Tok[] {
  const out: Tok[] = [];
  RE.lastIndex = 0;
  for (let i = 0; i < f.length; i = RE.lastIndex) {
    RE.lastIndex = i;
    const m = RE.exec(f);
    if (!m) throw new FErr('#NAME?');
    out.push({ k: (['ws', 'str', 'err', 'ref', 'num', 'id', 'op'] as const)[m.slice(1).findIndex((x) => x != null)], s: m[0] });
  }
  return out;
}
function parseRef(s: string): Ast {
  let sheet: string | undefined;
  const i = s.lastIndexOf('!');
  if (i >= 0) { sheet = s.slice(0, i).replace(/^'|'$/g, '').replace(/''/g, "'"); s = s.slice(i + 1); }
  const one = (x: string, end: boolean): Ref => {
    const m = /^(\$?)([A-Za-z]*)(\$?)(\d*)$/.exec(x)!;
    const rowOnly = !m[2];
    return { c: rowOnly ? (end ? MAXC - 1 : 0) : colIndex(m[2]), r: m[4] ? +m[4] - 1 : end ? MAXR - 1 : 0, ac: !!m[1], ar: rowOnly ? !!m[1] || !!m[3] : !!m[3] };
  };
  const [a, b] = s.split(':');
  return { t: 'ref', sheet, a: one(a, false), b: b ? one(b, true) : undefined };
}
const PREC: Record<string, number> = { '=': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '<>': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
export function parse(f: string): Ast {
  const T = tokenize(f).filter((t) => t.k !== 'ws');
  let i = 0;
  const is = (s: string) => T[i]?.k === 'op' && T[i].s === s;
  const need = (s: string) => { if (!is(s)) throw new FErr('#NAME?'); i++; };
  const expr = (min = 0): Ast => {
    let l = unary();
    for (;;) {
      const t = T[i];
      if (t?.k !== 'op' || !(t.s in PREC) || PREC[t.s] < min + 0.5) return l;
      i++;
      l = { t: 'bin', op: t.s, l, r: expr(PREC[t.s]) };
    }
  };
  const unary = (): Ast => {
    if (is('-') || is('+')) { const op = T[i++].s; return post({ t: 'un', op, x: unary() }); }
    return post(atom());
  };
  const post = (x: Ast): Ast => { while (is('%')) { i++; x = { t: 'un', op: '%', x }; } return x; };
  const atom = (): Ast => {
    const t = T[i++];
    if (!t) throw new FErr('#NAME?');
    switch (t.k) {
      case 'num': return { t: 'lit', v: parseFloat(t.s) };
      case 'str': return { t: 'lit', v: t.s.slice(1, -1).replace(/""/g, '"') };
      case 'err': return { t: 'lit', v: new FErr(t.s) };
      case 'ref': return parseRef(t.s);
      case 'id': {
        const u = t.s.toUpperCase();
        if (is('(')) {
          i++;
          const args: Ast[] = [];
          while (!is(')')) {
            if (is(',') || is(';')) { i++; args.push({ t: 'lit', v: null }); continue; }
            args.push(expr());
            if (is(',') || is(';')) { i++; if (is(')')) args.push({ t: 'lit', v: null }); } else if (!is(')')) throw new FErr('#NAME?');
          }
          i++;
          return { t: 'fn', n: u.replace(/^_XLFN\.(_XLWS\.)?/, ''), args };
        }
        return u === 'TRUE' || u === 'FALSE' ? { t: 'lit', v: u === 'TRUE' } : { t: 'name', n: u };
      }
      case 'op':
        if (t.s === '(') { const e = expr(); need(')'); return e; }
        if (t.s === '{') {
          const rows: Ast[][] = [[]];
          while (!is('}')) { if (is(',')) i++; else if (is(';')) { i++; rows.push([]); } else if (i >= T.length) throw new FErr('#NAME?'); else rows[rows.length - 1].push(unary()); }
          i++;
          return { t: 'arr', rows };
        }
    }
    throw new FErr('#NAME?');
  };
  const e = expr();
  if (i < T.length) throw new FErr('#NAME?');
  return e;
}

/** Rewrite every reference in a formula; `fn` returns null for a reference that no longer exists. */
function mapRefs(f: string, fn: (r: Ref, sheet: string | undefined, end: 0 | 1 | 2) => Ref | null): string {
  let toks: Tok[];
  try { toks = tokenize(f); } catch { return f; }
  return toks.map((t) => {
    if (t.k !== 'ref') return t.s;
    const bang = t.s.lastIndexOf('!') + 1, body = t.s.slice(bang), p = parseRef(t.s) as Extract<Ast, { t: 'ref' }>;
    const parts = body.split(':');
    const res = [p.a, p.b].filter(Boolean).map((r, i) => fn(r!, p.sheet, p.b ? ((i + 1) as 1 | 2) : 0));
    if (res.some((r) => !r || r.r < 0 || r.c < 0 || r.r >= MAXR || r.c >= MAXC)) return t.s.slice(0, bang) + '#REF!';
    return t.s.slice(0, bang) + res.map((r, i) => {
      const hasC = /[A-Za-z]/.test(parts[i]), hasR = /\d/.test(parts[i]);
      return (hasC ? (r!.ac ? '$' : '') + colName(r!.c) : '') + (hasR ? (r!.ar ? '$' : '') + (r!.r + 1) : '');
    }).join(':');
  }).join('');
}
/** Copy/fill: move relative references. */
export const shiftFormula = (f: string, dr: number, dc: number) =>
  dr || dc ? mapRefs(f, (r, _s, end) => ({ ...r, r: r.ar || (end && r.r === (end === 2 ? MAXR - 1 : -1)) ? r.r : r.r + dr, c: r.ac || (end === 2 && r.c === MAXC - 1) ? r.c : r.c + dc })) : f;
/** Rows/columns inserted (n > 0) or deleted (n < 0) at `at` on sheet `name`. */
export function adjustFormula(f: string, onSheet: string, name: string, axis: 'r' | 'c', at: number, n: number): string {
  const lim = axis === 'r' ? MAXR - 1 : MAXC - 1;
  return mapRefs(f, (r, s, end) => {
    if ((s ?? onSheet).toLowerCase() !== name.toLowerCase()) return r;
    const v = r[axis];
    if (v === lim && end === 2) return r;
    if (n > 0) return v >= at ? { ...r, [axis]: v + n } : r;
    if (v >= at - n) return { ...r, [axis]: v + n };
    if (v < at) return r;
    // Inside the deleted block: a range shrinks, a single cell is gone.
    return end === 1 ? { ...r, [axis]: at } : end === 2 && at > 0 ? { ...r, [axis]: at - 1 } : null;
  });
}
export const renameInFormula = (f: string, from: string, to: string) => {
  const q = /^[A-Za-z_]\w*$/.test(to) && !parseA1(to) ? to : `'${to.replace(/'/g, "''")}'`;
  let toks: Tok[];
  try { toks = tokenize(f); } catch { return f; }
  return toks.map((t) => {
    const b = t.k === 'ref' || t.k === 'id' ? t.s.lastIndexOf('!') : -1;
    return b > 0 && t.s.slice(0, b).replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase() === from.toLowerCase() ? q + t.s.slice(b) : t.s;
  }).join('');
};

/* ---------- values ---------- */
type Val = Scalar | FErr;
type Arr = Val[][];
type Any = Val | Arr;
const isErr = (v: unknown): v is FErr => v instanceof FErr;
const one = (v: Any): Val => (Array.isArray(v) ? v[0]?.[0] ?? null : v);
const arr = (v: Any): Arr => (Array.isArray(v) ? v : [[v]]);
const flat = (v: Any): Val[] => (Array.isArray(v) ? v.flat() : [v]);
function toNum(v: Val): number {
  if (isErr(v)) throw v;
  if (typeof v === 'number') return v;
  if (v == null || v === '') { if (v === '') throw new FErr('#VALUE!'); return 0; }
  if (typeof v === 'boolean') return +v;
  const p = parseInput(v);
  if (typeof p.v === 'number') return p.v;
  throw new FErr('#VALUE!');
}
const toStr = (v: Val): string => { if (isErr(v)) throw v; return v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'number' ? general(v) : v; };
const toBool = (v: Val): boolean => { if (isErr(v)) throw v; if (typeof v === 'string') { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; throw new FErr('#VALUE!'); } return !!v; };
function cmp(a: Val, b: Val): number {
  if (isErr(a)) throw a; if (isErr(b)) throw b;
  if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const rank = (x: Val) => (typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : 2);
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') { const x = a.toLowerCase(), y = (b as string).toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  return +a! - +b!;
}
/** SUMIF-style criteria: ">5", "<>x", "a*". */
function criterion(c: Val): (v: Val) => boolean {
  if (isErr(c)) return (v) => isErr(v) && v.code === c.code;
  if (typeof c !== 'string') return (v) => (c == null ? v == null || v === 0 : v === c || (typeof c === 'number' && typeof v === 'string' && v !== '' && +v === c));
  const m = /^(<=|>=|<>|=|<|>)?(.*)$/s.exec(c)!, op = m[1] ?? '=', p = parseInput(m[2]);
  const n = typeof p.v === 'number' || typeof p.v === 'boolean' ? p.v : null;
  if (op === '=' || op === '<>') {
    let test: (v: Val) => boolean;
    if (m[2] === '') test = (v) => v == null || v === '';
    else if (n != null) test = (v) => v === n || (typeof v === 'string' && typeof n === 'number' && v.trim() !== '' && +v === n);
    else { const re = wild(m[2]); test = (v) => typeof v === 'string' && re.test(v); }
    return op === '=' ? test : (v) => !test(v);
  }
  return (v) => {
    if (v == null || isErr(v) || typeof v !== (n != null ? typeof n : 'string')) return false;
    const d = cmp(v, n ?? m[2]);
    return op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0;
  };
}
const wild = (s: string) => new RegExp('^' + s.replace(/~([*?~])|([.+^${}()|[\]\\])|(\*)|(\?)/g, (_m, t, e, st, q) => (t ? '\\' + t : e ? '\\' + e : st ? '[\\s\\S]*' : q ? '[\\s\\S]' : '')) + '$', 'i');

/* ---------- dates: Excel serials ---------- */
const DAY = 86400000, EPOCH = Date.UTC(1899, 11, 30);
export const serial = (y: number, m: number, d: number) => { const x = new Date(0); x.setUTCFullYear(y, m, d); const s = Math.round((x.getTime() - EPOCH) / DAY); return s < 61 ? s - 1 : s; };
const fromSerial = (n: number) => new Date(EPOCH + Math.floor(n < 60 ? n + 1 : n) * DAY);
const nowSerial = () => { const d = new Date(); return serial(d.getFullYear(), d.getMonth(), d.getDate()) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400; };

/* ---------- functions ---------- */
/** Numbers for SUM-like functions: text and booleans inside ranges are ignored. */
const nums = (args: Any[]): number[] => {
  const out: number[] = [];
  for (const a of args) {
    if (Array.isArray(a)) { for (const r of a) for (const v of r) { if (isErr(v)) throw v; if (typeof v === 'number') out.push(v); } }
    else out.push(toNum(a));
  }
  return out;
};
const n0 = (a: Any | undefined, d: number) => (a === undefined || a === null ? d : toNum(one(a)));
const roundTo = (x: number, d: number, f: (n: number) => number) => { const s = Math.sign(x) || 1, a = Math.abs(x); return s * (d >= 0 ? +(f(+(a + 'e' + d)) + 'e-' + d) || f(a * 10 ** d) / 10 ** d : f(a / 10 ** -d) * 10 ** -d); };
function matchIn(key: Val, list: Val[], mode: number): number {
  if (isErr(key)) throw key;
  if (mode === 0) {
    const re = typeof key === 'string' && /[*?~]/.test(key) ? wild(key) : null;
    return list.findIndex((v) => !isErr(v) && v != null && (re ? typeof v === 'string' && re.test(v) : typeof v === typeof key && cmp(v, key) === 0));
  }
  let best = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i];
    if (v == null || isErr(v) || typeof v !== typeof key) continue;
    const d = cmp(v, key);
    if (mode > 0 ? d <= 0 : d >= 0) best = i; else break;
  }
  return best;
}
const need = (i: number) => { if (i < 0) throw new FErr('#N/A'); return i; };
const ifs = (args: Any[], from: number) => {
  const tests: { a: Val[]; f: (v: Val) => boolean }[] = [];
  for (let i = from; i + 1 < args.length; i += 2) tests.push({ a: flat(args[i]), f: criterion(one(args[i + 1])) });
  return (i: number) => tests.every((t) => t.f(t.a[i] ?? null));
};
const FN: Record<string, (...a: Any[]) => Any> = {
  SUM: (...a) => nums(a).reduce((x, y) => x + y, 0),
  AVERAGE: (...a) => { const n = nums(a); if (!n.length) throw new FErr('#DIV/0!'); return n.reduce((x, y) => x + y, 0) / n.length; },
  MIN: (...a) => nums(a).reduce((x, y) => Math.min(x, y), Infinity) as number, MAX: (...a) => nums(a).reduce((x, y) => Math.max(x, y), -Infinity),
  PRODUCT: (...a) => nums(a).reduce((x, y) => x * y, 1),
  COUNT: (...a) => a.flatMap(flat).filter((v) => typeof v === 'number').length,
  COUNTA: (...a) => a.flatMap(flat).filter((v) => v != null).length,
  COUNTBLANK: (a) => flat(a).filter((v) => v == null || v === '').length,
  COUNTIF: (r, c) => flat(r).filter(criterion(one(c))).length,
  COUNTIFS: (...a) => { const t = ifs(a, 0); return flat(a[0]).filter((_, i) => t(i)).length; },
  SUMIF: (r, c, s) => { const f = criterion(one(c)), v = flat(s ?? r); return flat(r).reduce<number>((n, x, i) => n + (f(x) && typeof v[i] === 'number' ? (v[i] as number) : 0), 0); },
  SUMIFS: (s, ...a) => { const t = ifs(a, 0); return flat(s).reduce<number>((n, x, i) => n + (typeof x === 'number' && t(i) ? x : 0), 0); },
  AVERAGEIF: (r, c, s) => { const f = criterion(one(c)), v = flat(s ?? r); return FN.AVERAGE([flat(r).map((x, i) => (f(x) ? v[i] : null))]); },
  AVERAGEIFS: (s, ...a) => { const t = ifs(a, 0); return FN.AVERAGE([flat(s).map((x, i) => (t(i) ? x : null))]); },
  MINIFS: (s, ...a) => { const t = ifs(a, 0); return FN.MIN([flat(s).map((x, i) => (t(i) ? x : null))]); },
  MAXIFS: (s, ...a) => { const t = ifs(a, 0); return FN.MAX([flat(s).map((x, i) => (t(i) ? x : null))]); },
  SUMPRODUCT: (...a) => { const l = a.map(flat); l.forEach((x) => x.forEach((v) => { if (isErr(v)) throw v; })); return l[0].reduce<number>((n, _, i) => n + l.reduce((p, x) => p * (typeof x[i] === 'number' ? (x[i] as number) : 0), 1), 0); },
  ROUND: (x, d) => roundTo(toNum(one(x)), n0(d, 0), Math.round), ROUNDUP: (x, d) => roundTo(toNum(one(x)), n0(d, 0), Math.ceil), ROUNDDOWN: (x, d) => roundTo(toNum(one(x)), n0(d, 0), Math.floor),
  TRUNC: (x, d) => roundTo(toNum(one(x)), n0(d, 0), Math.floor), INT: (x) => Math.floor(toNum(one(x))), ABS: (x) => Math.abs(toNum(one(x))),
  SQRT: (x) => { const n = toNum(one(x)); if (n < 0) throw new FErr('#NUM!'); return Math.sqrt(n); },
  MOD: (x, y) => { const d = toNum(one(y)); if (!d) throw new FErr('#DIV/0!'); const n = toNum(one(x)); return n - d * Math.floor(n / d); },
  POWER: (x, y) => toNum(one(x)) ** toNum(one(y)), PI: () => Math.PI, RAND: () => Math.random(),
  RANDBETWEEN: (a, b) => { const l = Math.ceil(toNum(one(a))); return l + Math.floor(Math.random() * (Math.floor(toNum(one(b))) - l + 1)); },
  AND: (...a) => a.flatMap(flat).filter((v) => v != null).every(toBool), OR: (...a) => a.flatMap(flat).filter((v) => v != null).some(toBool), NOT: (x) => !toBool(one(x)),
  XOR: (...a) => a.flatMap(flat).filter((v) => v != null).filter(toBool).length % 2 === 1, TRUE: () => true, FALSE: () => false, NA: () => { throw new FErr('#N/A'); },
  LEN: (x) => toStr(one(x)).length, LEFT: (x, n) => toStr(one(x)).slice(0, n0(n, 1)), RIGHT: (x, n) => { const s = toStr(one(x)), k = n0(n, 1); return k ? s.slice(-k) : ''; },
  MID: (x, a, n) => toStr(one(x)).substr(toNum(one(a)) - 1, toNum(one(n))), UPPER: (x) => toStr(one(x)).toUpperCase(), LOWER: (x) => toStr(one(x)).toLowerCase(),
  TRIM: (x) => toStr(one(x)).trim().replace(/ +/g, ' '), VALUE: (x) => toNum(one(x)), T: (x) => { const v = one(x); return typeof v === 'string' ? v : ''; }, N: (x) => { const v = one(x); return typeof v === 'number' ? v : v === true ? 1 : 0; },
  CONCAT: (...a) => a.flatMap(flat).map(toStr).join(''), CONCATENATE: (...a) => a.map((x) => toStr(one(x))).join(''),
  TEXTJOIN: (d, e, ...a) => a.flatMap(flat).map(toStr).filter((s) => s || !toBool(one(e))).join(toStr(one(d))),
  TEXT: (v, f) => { const x = one(v); if (isErr(x)) throw x; return format(typeof x === 'string' ? parseInput(x).v ?? x : x, toStr(one(f))).text; },
  EXACT: (a, b) => toStr(one(a)) === toStr(one(b)), REPT: (s, n) => toStr(one(s)).repeat(Math.max(0, toNum(one(n)))),
  FIND: (a, b, s) => { const i = toStr(one(b)).indexOf(toStr(one(a)), n0(s, 1) - 1); if (i < 0) throw new FErr('#VALUE!'); return i + 1; },
  SEARCH: (a, b, s) => { const st = n0(s, 1) - 1, m = new RegExp(wild(toStr(one(a))).source.slice(1, -1), 'i').exec(toStr(one(b)).slice(st)); if (!m) throw new FErr('#VALUE!'); return m.index + st + 1; },
  SUBSTITUTE: (s, a, b, n) => { const t = toStr(one(s)), x = toStr(one(a)), y = toStr(one(b)); if (!x) return t; if (n == null) return t.split(x).join(y); const p = t.split(x), k = toNum(one(n)); return p.length > k ? p.slice(0, k).join(x) + y + p.slice(k).join(x) : t; },
  ISERROR: (x) => isErr(one(x)), ISERR: (x) => { const v = one(x); return isErr(v) && v.code !== '#N/A'; }, ISNA: (x) => { const v = one(x); return isErr(v) && v.code === '#N/A'; },
  ISBLANK: (x) => one(x) == null, ISNUMBER: (x) => typeof one(x) === 'number', ISTEXT: (x) => typeof one(x) === 'string', ISLOGICAL: (x) => typeof one(x) === 'boolean',
  VLOOKUP: (k, t, c, m) => { const a = arr(t), col = toNum(one(c)) - 1; const i = need(matchIn(one(k), a.map((r) => r[0]), m === undefined || toBool(one(m)) ? 1 : 0)); if (col < 0 || col >= a[0].length) throw new FErr('#REF!'); return a[i][col]; },
  HLOOKUP: (k, t, c, m) => { const a = arr(t), row = toNum(one(c)) - 1; const i = need(matchIn(one(k), a[0], m === undefined || toBool(one(m)) ? 1 : 0)); if (!a[row]) throw new FErr('#REF!'); return a[row][i]; },
  XLOOKUP: (k, l, r, nf, mode) => {
    const L = flat(l), key = one(k), md = n0(mode, 0);
    let i = matchIn(key, L, 0);
    if (i < 0 && Math.abs(md) === 1) L.forEach((v, j) => { if (v == null || isErr(v) || typeof v !== typeof key) return; const d = cmp(v, key); if ((md < 0 ? d < 0 : d > 0) && (i < 0 || (md < 0 ? cmp(v, L[i]) > 0 : cmp(v, L[i]) < 0))) i = j; });
    if (i < 0) { if (nf != null) return nf; throw new FErr('#N/A'); }
    const R = arr(r);
    return arr(l).length > 1 ? [R[i]] : R.map((x) => [x[i]]);
  },
  LOOKUP: (k, l, r) => { const a = arr(l); const keys = a.length === 1 ? a[0] : a.map((x) => x[0]); const i = need(matchIn(one(k), keys, 1)); return r != null ? flat(r)[i] : a.length === 1 ? a[0][i] : a[i][a[i].length - 1]; },
  MATCH: (k, l, m) => need(matchIn(one(k), flat(l), n0(m, 1))) + 1,
  INDEX: (t, r, c) => { const a = arr(t); let y = n0(r, 0), x = n0(c, 0); if (a.length === 1 && c == null) { x = y; y = 1; } if (y > a.length || x > a[0].length || y < 0 || x < 0) throw new FErr('#REF!'); if (!y && !x) return a; if (!y) return a.map((q) => [q[x - 1]]); return !x ? (a[0].length === 1 ? a[y - 1][0] : [a[y - 1]]) : a[y - 1][x - 1]; },
  ROWS: (a) => arr(a).length, COLUMNS: (a) => arr(a)[0].length, TRANSPOSE: (a) => { const x = arr(a); return x[0].map((_, i) => x.map((r) => r[i])); },
  LARGE: (a, k) => { const n = nums([a]).sort((x, y) => y - x)[toNum(one(k)) - 1]; if (n == null) throw new FErr('#NUM!'); return n; }, SMALL: (a, k) => { const n = nums([a]).sort((x, y) => x - y)[toNum(one(k)) - 1]; if (n == null) throw new FErr('#NUM!'); return n; },
  MEDIAN: (...a) => { const n = nums(a).sort((x, y) => x - y); if (!n.length) throw new FErr('#NUM!'); const m = n.length >> 1; return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2; },
  RANK: (v, l, o) => { const x = toNum(one(v)), n = nums([l]); if (!n.includes(x)) throw new FErr('#N/A'); return n.filter((y) => (n0(o, 0) ? y < x : y > x)).length + 1; },
  DATE: (y, m, d) => { const Y = toNum(one(y)); return serial(Y < 1900 ? Y + 1900 : Y, toNum(one(m)) - 1, toNum(one(d))); }, TODAY: () => Math.floor(nowSerial()), NOW: () => nowSerial(),
  YEAR: (d) => fromSerial(toNum(one(d))).getUTCFullYear(), MONTH: (d) => fromSerial(toNum(one(d))).getUTCMonth() + 1, DAY: (d) => fromSerial(toNum(one(d))).getUTCDate(),
  HOUR: (d) => Math.floor(((toNum(one(d)) % 1) * 24 + 1e-9) % 24), MINUTE: (d) => Math.floor(((toNum(one(d)) % 1) * 1440 + 1e-7) % 60), SECOND: (d) => Math.round((toNum(one(d)) % 1) * 86400) % 60,
  TIME: (h, m, s) => ((toNum(one(h)) * 3600 + toNum(one(m)) * 60 + toNum(one(s))) / 86400) % 1, DAYS: (a, b) => Math.floor(toNum(one(a))) - Math.floor(toNum(one(b))),
  WEEKDAY: (d, t) => { const w = fromSerial(toNum(one(d))).getUTCDay(), k = n0(t, 1); return k === 2 ? ((w + 6) % 7) + 1 : k === 3 ? (w + 6) % 7 : w + 1; },
  EDATE: (d, m) => { const x = fromSerial(toNum(one(d))), t = x.getUTCMonth() + Math.trunc(toNum(one(m))); const last = new Date(Date.UTC(x.getUTCFullYear(), t + 1, 0)).getUTCDate(); return serial(x.getUTCFullYear(), t, Math.min(x.getUTCDate(), last)); },
  EOMONTH: (d, m) => { const x = fromSerial(toNum(one(d))); return serial(x.getUTCFullYear(), x.getUTCMonth() + Math.trunc(toNum(one(m))) + 1, 0); },
  DATEVALUE: (s) => Math.floor(toNum(one(s))),
  DATEDIF: (a, b, u) => { const x = fromSerial(toNum(one(a))), y = fromSerial(toNum(one(b))); if (x > y) throw new FErr('#NUM!'); const m = (y.getUTCFullYear() - x.getUTCFullYear()) * 12 + y.getUTCMonth() - x.getUTCMonth() - (y.getUTCDate() < x.getUTCDate() ? 1 : 0); const k = toStr(one(u)).toUpperCase(); return k === 'D' ? Math.round((+y - +x) / DAY) : k === 'M' ? m : k === 'Y' ? Math.floor(m / 12) : k === 'YM' ? m % 12 : (() => { throw new FErr('#NUM!'); })(); },
};
for (const k of ['MIN', 'MAX', 'MINIFS', 'MAXIFS']) { const f = FN[k]; FN[k] = (...a) => { const v = f(...a); return Number.isFinite(v as number) ? v : 0; }; }
FN['RANK.EQ'] = FN.RANK;
/** Functions that see errors rather than failing on them, or evaluate lazily. */
const LAZY = new Set(['IF', 'IFERROR', 'IFNA', 'IFS', 'SWITCH', 'CHOOSE', 'ROW', 'COLUMN', 'INDIRECT', 'OFFSET', 'SUBTOTAL', 'AGGREGATE']);
export const FUNCTION_NAMES = [...new Set([...Object.keys(FN), ...LAZY, ...Object.keys(FX).filter((k) => /^[A-Z][A-Z0-9.]+$/.test(k) && typeof (FX as any)[k] === 'function')])].filter((k) => k !== 'AGGREGATE').sort();

const ALIAS: Record<string, string> = { STDEV: 'STDEV.S', STDEVP: 'STDEV.P', VAR: 'VAR.S', VARP: 'VAR.P', MODE: 'MODE.SNGL', PERCENTILE: 'PERCENTILE.INC', QUARTILE: 'QUARTILE.INC', PERCENTRANK: 'PERCENTRANK.INC', COVAR: 'COVARIANCE.P', NORMDIST: 'NORM.DIST', NORMINV: 'NORM.INV', NORMSDIST: 'NORM.S.DIST', NORMSINV: 'NORM.S.INV', TDIST: 'T.DIST', CONFIDENCE: 'CONFIDENCE.NORM', POISSON: 'POISSON.DIST', BINOMDIST: 'BINOM.DIST', EXPONDIST: 'EXPON.DIST', WEIBULL: 'WEIBULL.DIST' };

const cacheAst = new Map<string, Ast | FErr>();
function ast(f: string): Ast | FErr {
  let a = cacheAst.get(f);
  if (!a) {
    try { a = parse(f); } catch (e) { a = e instanceof FErr ? e : new FErr('#NAME?'); }
    if (cacheAst.size > 50000) cacheAst.clear();
    cacheAst.set(f, a);
  }
  return a;
}

/* ---------- evaluation ---------- */
/** Evaluates on demand and remembers results; make a new one after each change. */
export class Calc {
  private memo = new Map<string, Val>();
  private busy = new Set<string>();
  private byName: Map<string, number>;
  private extent = new Map<number, { r: number; c: number }>();
  constructor(private book: SheetData) { this.byName = new Map(book.sheets.map((s, i) => [s.name.toLowerCase(), i])); }

  get(si: number, r: number, c: number): Val {
    const cell = this.book.sheets[si]?.rows[r]?.[c];
    if (!cell) return null;
    if (cell.f == null) return cell.v ?? null;
    const key = `${si},${r},${c}`;
    const hit = this.memo.get(key);
    if (hit !== undefined) return hit;
    // Walk dependencies with an explicit stack so long chains can't overflow.
    const stack = [{ si, r, c, key, open: false }];
    while (stack.length) {
      const t = stack[stack.length - 1];
      if (this.memo.has(t.key)) { stack.pop(); if (t.open) this.busy.delete(t.key); continue; }
      const x = this.book.sheets[t.si].rows[t.r][t.c], tree = ast(x.f!);
      if (!t.open) {
        t.open = true;
        this.busy.add(t.key);
        if (!isErr(tree)) for (const d of this.deps(tree, t.si)) if (!this.memo.has(d.key) && !this.busy.has(d.key)) stack.push({ ...d, open: false });
        if (stack[stack.length - 1] !== t) continue;
      }
      this.memo.set(t.key, this.compute(tree, t.si, t.r, t.c, x));
      this.busy.delete(t.key);
      stack.pop();
    }
    return this.memo.get(key) ?? null;
  }
  /** Work out a formula that isn't in a cell. */
  run(f: string, si: number, r: number, c: number): Val {
    const tree = ast(f);
    try { return isErr(tree) ? tree : one(this.ev(tree, si, r, c)); } catch (e) { return e instanceof FErr ? e : new FErr('#VALUE!'); }
  }
  private compute(tree: Ast | FErr, si: number, r: number, c: number, cell: Cell): Val {
    let v: Val;
    try { v = isErr(tree) ? tree : one(this.ev(tree, si, r, c)); } catch (e) { v = e instanceof FErr ? e : new FErr('#VALUE!'); }
    // A function we don't have: show the result the file came with.
    if (isErr(v) && v.code === '#NAME?' && cell.v != null) return cell.v;
    if (typeof v === 'number' && !Number.isFinite(v)) v = new FErr('#NUM!');
    return v ?? 0;
  }
  private bounds(si: number) {
    let e = this.extent.get(si);
    if (!e) {
      e = { r: -1, c: -1 };
      for (const [r, row] of Object.entries(this.book.sheets[si].rows)) { e.r = Math.max(e.r, +r); for (const c in row) e.c = Math.max(e.c, +c); }
      this.extent.set(si, e);
    }
    return e;
  }
  private area(n: Extract<Ast, { t: 'ref' }>, si: number) {
    const s = n.sheet == null ? si : this.byName.get(n.sheet.toLowerCase());
    if (s == null) throw new FErr('#REF!');
    const b = n.b ?? n.a;
    return { s, r1: Math.min(n.a.r, b.r), r2: Math.max(n.a.r, b.r), c1: Math.min(n.a.c, b.c), c2: Math.max(n.a.c, b.c) };
  }
  private *deps(n: Ast, si: number): Generator<{ si: number; r: number; c: number; key: string }> {
    switch (n.t) {
      case 'ref': {
        let a;
        try { a = this.area(n, si); } catch { return; }
        const rows = this.book.sheets[a.s].rows, e = this.bounds(a.s);
        for (let r = a.r1; r <= Math.min(a.r2, e.r); r++) { const row = rows[r]; if (row) for (let c = a.c1; c <= Math.min(a.c2, e.c); c++) if (row[c]?.f != null) yield { si: a.s, r, c, key: `${a.s},${r},${c}` }; }
        break;
      }
      case 'name': { const d = this.named(n.n); if (d) yield* this.deps(d, si); break; }
      case 'fn': for (const x of n.args) yield* this.deps(x, si); break;
      case 'un': yield* this.deps(n.x, si); break;
      case 'bin': yield* this.deps(n.l, si); yield* this.deps(n.r, si); break;
    }
  }
  private named(n: string): Ast | null {
    const d = Object.entries(this.book.names ?? {}).find(([k]) => k.toUpperCase() === n)?.[1];
    const a = d ? ast(d) : null;
    return a && !isErr(a) ? a : null;
  }
  private read(a: { s: number; r1: number; r2: number; c1: number; c2: number }): Any {
    const at = (r: number, c: number): Val => {
      if (this.busy.has(`${a.s},${r},${c}`)) throw new FErr('#CYCLE!');
      return this.get(a.s, r, c);
    };
    if (a.r1 === a.r2 && a.c1 === a.c2) return at(a.r1, a.c1);
    const e = this.bounds(a.s), out: Arr = [];
    // Whole-row/column references stop at the used area.
    const r2 = a.r2 - a.r1 > 5000 ? Math.max(a.r1, Math.min(a.r2, e.r)) : a.r2, c2 = a.c2 - a.c1 > 500 ? Math.max(a.c1, Math.min(a.c2, e.c)) : a.c2;
    for (let r = a.r1; r <= r2; r++) { const row: Val[] = []; for (let c = a.c1; c <= c2; c++) row.push(at(r, c)); out.push(row); }
    return out;
  }
  private ev(n: Ast, si: number, r: number, c: number): Any {
    switch (n.t) {
      case 'lit': if (isErr(n.v)) throw n.v; return n.v;
      case 'arr': return n.rows.map((x) => x.map((y) => one(this.ev(y, si, r, c))));
      case 'ref': return this.read(this.area(n, si));
      case 'name': { const d = this.named(n.n); if (!d) throw new FErr('#NAME?'); return this.ev(d, si, r, c); }
      case 'un': return this.map(this.ev(n.x, si, r, c), (v) => (n.op === '-' ? -toNum(v) : n.op === '%' ? toNum(v) / 100 : v));
      case 'bin': return this.zip(this.ev(n.l, si, r, c), this.ev(n.r, si, r, c), (a, b) => binop(n.op, a, b));
      case 'fn': return this.call(n, si, r, c);
    }
  }
  private map(x: Any, f: (v: Val) => Val): Any {
    const g = (v: Val) => { try { return f(v); } catch (e) { if (e instanceof FErr) return e; throw e; } };
    return Array.isArray(x) ? x.map((q) => q.map(g)) : f(x);
  }
  private zip(a: Any, b: Any, f: (x: Val, y: Val) => Val): Any {
    if (!Array.isArray(a) && !Array.isArray(b)) return f(a, b);
    const A = arr(a), B = arr(b), R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length);
    const pick = (x: Arr, i: number, j: number) => { const q = x[x.length === 1 ? 0 : i]; return q ? q[q.length === 1 ? 0 : j] ?? null : new FErr('#N/A'); };
    return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => { try { return f(pick(A, i, j), pick(B, i, j)); } catch (e) { if (e instanceof FErr) return e; throw e; } }));
  }
  private call(n: Extract<Ast, { t: 'fn' }>, si: number, r: number, c: number): Any {
    const E = (i: number) => (n.args[i] ? this.ev(n.args[i], si, r, c) : null);
    const soft = (i: number): Any => { try { return E(i); } catch (e) { if (e instanceof FErr) return e; throw e; } };
    switch (n.n) {
      case 'IF': {
        const t = E(0);
        if (Array.isArray(t)) { const a = n.args[1] ? soft(1) : true, b = n.args[2] ? soft(2) : false; return this.zip(this.zip(t, a, (x, y) => (toBool(x) ? y : new FErr('\0'))), b, (x, y) => (isErr(x) && x.code === '\0' ? y : x)); }
        return toBool(t) ? (n.args[1] ? E(1) : true) : n.args[2] ? E(2) : false;
      }
      case 'IFERROR': { const v = soft(0); return Array.isArray(v) ? this.map(v, (x) => (isErr(x) ? one(E(1)) : x)) : isErr(v) ? E(1) : v; }
      case 'IFNA': { const v = soft(0); return isErr(one(v)) && (one(v) as FErr).code === '#N/A' ? E(1) : v; }
      case 'IFS': for (let i = 0; i + 1 < n.args.length; i += 2) if (toBool(one(E(i)))) return E(i + 1); throw new FErr('#N/A');
      case 'SWITCH': { const v = one(E(0)); let i = 1; for (; i + 1 < n.args.length; i += 2) if (cmp(v, one(E(i))) === 0) return E(i + 1); if (i < n.args.length) return E(i); throw new FErr('#N/A'); }
      case 'CHOOSE': { const i = Math.floor(toNum(one(E(0)))); if (i < 1 || i >= n.args.length) throw new FErr('#VALUE!'); return E(i); }
      case 'ROW': { const a = n.args[0]; return a?.t === 'ref' ? (a.b && a.b.r - a.a.r < 100000 ? Array.from({ length: a.b.r - a.a.r + 1 }, (_, i) => [a.a.r + 1 + i]) : a.a.r + 1) : r + 1; }
      case 'COLUMN': { const a = n.args[0]; return a?.t === 'ref' ? (a.b ? [Array.from({ length: a.b.c - a.a.c + 1 }, (_, i) => a.a.c + 1 + i)] : a.a.c + 1) : c + 1; }
      case 'INDIRECT': { const a = ast(toStr(one(E(0)))); if (isErr(a) || (a.t !== 'ref' && a.t !== 'name')) throw new FErr('#REF!'); return this.ev(a, si, r, c); }
      case 'OFFSET': {
        const a = n.args[0];
        if (a?.t !== 'ref') throw new FErr('#VALUE!');
        const q = this.area(a, si), dr = toNum(one(E(1))), dc = toNum(one(E(2))), h = n0(E(3), q.r2 - q.r1 + 1), w = n0(E(4), q.c2 - q.c1 + 1);
        const z = { s: q.s, r1: q.r1 + dr, c1: q.c1 + dc, r2: q.r1 + dr + h - 1, c2: q.c1 + dc + w - 1 };
        if (z.r1 < 0 || z.c1 < 0) throw new FErr('#REF!');
        return this.read(z);
      }
      case 'SUBTOTAL': case 'AGGREGATE': {
        const f = ['AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'PRODUCT', 'STDEV.S', 'STDEV.P', 'SUM', 'VAR.S', 'VAR.P'][(toNum(one(E(0))) % 100) - 1];
        const from = n.n === 'SUBTOTAL' ? 1 : 2;
        // Nested subtotals inside the range are not counted twice.
        const vals = n.args.slice(from).map((a, i) => {
          const v = E(i + from);
          if (a.t !== 'ref' || !Array.isArray(v)) return v;
          const q = this.area(a, si), rows = this.book.sheets[q.s].rows;
          return v.map((row, y) => row.map((x, k) => (/^\s*SUBTOTAL\(/i.test(rows[q.r1 + y]?.[q.c1 + k]?.f ?? '') || (from === 2 && isErr(x)) ? null : x)));
        });
        return this.fn(f, vals);
      }
    }
    const softArgs = /^(IS|COUNT$|COUNTA$|TYPE$|ERROR\.TYPE$)/.test(n.n);
    return this.fn(n.n, n.args.map((_, i) => (softArgs ? soft(i) : E(i))));
  }
  private fn(name: string, args: Any[]): Any {
    if (FN[name]) return FN[name](...args);
    name = ALIAS[name] ?? name;
    let f: any = FX;
    for (const p of name.split('.')) f = f?.[p];
    f ??= (FX as any)[name.replace(/\./g, '')];
    if (typeof f !== 'function' || !/^[A-Z][A-Z0-9.]*$/.test(name)) throw new FErr('#NAME?');
    for (const a of args) for (const v of flat(a)) if (isErr(v)) throw v;
    const out = f(...args.map((a) => (Array.isArray(a) ? (a.length === 1 ? a[0] : a) : a ?? undefined)));
    const conv = (v: any): Val => {
      if (v instanceof Error) throw new FErr(/^#/.test(v.message) ? v.message : '#VALUE!');
      if (v instanceof Date) return serial(v.getFullYear(), v.getMonth(), v.getDate());
      return v === undefined ? null : typeof v === 'object' && v !== null ? String(v) : v;
    };
    return Array.isArray(out) ? out.map((q: any) => (Array.isArray(q) ? q.map(conv) : [conv(q)])) : conv(out);
  }
}
function binop(op: string, a: Val, b: Val): Val {
  switch (op) {
    case '+': return toNum(a) + toNum(b);
    case '-': return toNum(a) - toNum(b);
    case '*': return toNum(a) * toNum(b);
    case '/': { const x = toNum(a), d = toNum(b); if (!d) throw new FErr('#DIV/0!'); return x / d; }
    case '^': return toNum(a) ** toNum(b);
    case '&': return toStr(a) + toStr(b);
    case '=': return cmp(a, b) === 0; case '<>': return cmp(a, b) !== 0;
    case '<': return cmp(a, b) < 0; case '>': return cmp(a, b) > 0; case '<=': return cmp(a, b) <= 0; default: return cmp(a, b) >= 0;
  }
}

/* ---------- typing and display ---------- */
export const general = (n: number): string => { if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n); return SSF.format('General', n).length <= 11 && Math.abs(n) >= 1e-9 ? String(+n.toPrecision(15)) : String(+n.toPrecision(15)); };
export function format(v: Scalar | FErr | undefined, nf?: string): { text: string; color?: string } {
  if (v == null) return { text: '' };
  if (isErr(v)) return { text: v.code };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
  if (typeof v === 'string') { if (nf?.includes('@') && nf !== '@') try { return { text: SSF.format(nf, v) }; } catch { /* fall through */ } return { text: v }; }
  if (!nf || nf === 'General' || nf === '@') return { text: SSF.format('General', v) };
  try {
    const sec = nf.split(';'), part = v < 0 && sec[1] ? sec[1] : v === 0 && sec[2] ? sec[2] : sec[0];
    const col = /\[(red|blue|green|cyan|magenta|yellow|white|black)\]/i.exec(part)?.[1].toLowerCase();
    return { text: SSF.format(nf, v), color: col === 'green' ? '#00aa00' : col };
  } catch { return { text: general(v) }; }
}
export const isDateFmt = (nf?: string) => !!nf && SSF.is_date(nf);

/** What the user typed -> value, and the number format it implies. */
export function parseInput(s: string): { v: Scalar; nf?: string } {
  const t = s.trim();
  if (t === '') return { v: null };
  if (/^true$/i.test(t)) return { v: true };
  if (/^false$/i.test(t)) return { v: false };
  let m = /^([-+]?)([$€£¥₹]?)([-+]?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(e[-+]?\d+)?\s*(%?)$/i.exec(t);
  if (m) {
    const n = parseFloat(m[4].replace(/,/g, '') + (m[5] ?? '')) * (m[1] === '-' || m[3] === '-' ? -1 : 1);
    const dec = /\.\d/.test(m[4]);
    if (m[6]) return { v: +(n / 100).toPrecision(15), nf: dec ? '0.00%' : '0%' };
    if (m[2]) return { v: n, nf: `"${m[2]}"#,##0${dec ? '.00' : ''}` };
    return { v: n, nf: m[4].includes(',') ? (dec ? '#,##0.00' : '#,##0') : undefined };
  }
  const date = (y: number, mo: number, d: number, nf: string) => {
    const x = new Date(Date.UTC(y, mo - 1, d));
    return y >= 1900 && y < 10000 && x.getUTCMonth() === mo - 1 && x.getUTCDate() === d ? { v: serial(y, mo - 1, d) as Scalar, nf } : null;
  };
  const time = (x: string | undefined) => { const q = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$/i.exec(x ?? ''); if (!q || +q[2] > 59 || +(q[3] ?? 0) > 59) return null; let h = +q[1]; if (q[4]) { if (h > 12 || !h) return null; h = (h % 12) + (/pm/i.test(q[4]) ? 12 : 0); } return h > 23 ? null : { f: (h * 3600 + +q[2] * 60 + +(q[3] ?? 0)) / 86400, nf: `h:mm${q[3] ? ':ss' : ''}${q[4] ? ' AM/PM' : ''}` }; };
  const tm = time(t);
  if (tm) return { v: tm.f, nf: tm.nf };
  m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d.*))?$/.exec(t);
  if (m) { const d = date(+m[1], +m[2], +m[3], 'yyyy-mm-dd'), q = time(m[4]); if (d && (!m[4] || q)) return q ? { v: (d.v as number) + q.f, nf: 'yyyy-mm-dd h:mm' } : d; }
  m = /^(\d{1,2})[/.](\d{1,2})[/.](\d{4}|\d{2})$/.exec(t);
  if (m) {
    const y = m[3].length === 2 ? +m[3] + (+m[3] < 50 ? 2000 : 1900) : +m[3], dmy = DMY;
    const d = date(y, dmy ? +m[2] : +m[1], dmy ? +m[1] : +m[2], dmy ? 'dd/mm/yyyy' : 'm/d/yyyy');
    if (d) return d;
  }
  m = /^(\d{1,2})[- ]([a-z]{3,9})[- ,]+(\d{4})$/i.exec(t) ?? (((q) => q && [q[0], q[2], q[1], q[3]]) (/^([a-z]{3,9})\.? (\d{1,2}),? (\d{4})$/i.exec(t)) as any);
  if (m) { const i = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].indexOf(m[2].slice(0, 3).toLowerCase()); const d = i >= 0 ? date(+m[3], i + 1, +m[1], 'd-mmm-yyyy') : null; if (d) return d; }
  return { v: s };
}
/** Does this device write day before month? */
const DMY = (() => { try { return new Date(2020, 11, 25).toLocaleDateString().startsWith('25'); } catch { return false; } })();

export function makeCell(input: string, old: Cell | undefined, styles: CellStyle[]): { cell: Cell | undefined; nf?: string } {
  const m = typed(input, old, styles);
  return old?.n ? { ...m, cell: { ...m.cell, n: old.n } } : m; // a note stays with its cell
}
function typed(input: string, old: Cell | undefined, styles: CellStyle[]): { cell: Cell | undefined; nf?: string } {
  const s = old?.s;
  const text = styles[s ?? 0]?.nf === '@';
  if (input === '') return { cell: s ? { s } : undefined };
  if (!text && input.length > 1 && input[0] === '=') return { cell: { f: input.slice(1), ...(s ? { s } : {}) } };
  if (text || input[0] === "'") return { cell: { v: input[0] === "'" ? input.slice(1) : input, ...(s ? { s } : {}) } };
  const p = parseInput(input);
  const cur = styles[s ?? 0]?.nf;
  return { cell: { v: p.v, ...(s ? { s } : {}) }, nf: p.nf && (!cur || cur === 'General') ? p.nf : undefined };
}
/** Text to show when editing a cell. */
export function editText(cell: Cell | undefined, st: CellStyle | undefined): string {
  if (!cell) return '';
  if (cell.f != null) return '=' + cell.f;
  if (typeof cell.v === 'number') {
    if (st?.nf && isDateFmt(st.nf)) return format(cell.v, cell.v < 1 ? 'h:mm:ss' : cell.v % 1 ? 'yyyy-mm-dd h:mm' : 'yyyy-mm-dd').text;
    if (st?.nf?.includes('%')) return general(+(cell.v * 100).toPrecision(15)) + '%';
    return general(cell.v);
  }
  if (typeof cell.v === 'string') return st?.nf !== '@' && (cell.v[0] === '=' || cell.v[0] === "'" || typeof parseInput(cell.v).v !== 'string') ? "'" + cell.v : cell.v;
  return format(cell.v).text;
}
