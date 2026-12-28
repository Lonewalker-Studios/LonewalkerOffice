import { newSheet, type Cell, type CellStyle, type Merge, type Row, type Sheet, type SheetData } from '../types';
import { shiftChartRefs } from '../chart/model';
import { adjustFormula, colName, MAXC, MAXR, shiftFormula } from './formula';

/** Everything here returns new objects and shares what didn't change, so undo is just keeping the old book. */
export const setSheet = (b: SheetData, i: number, s: Sheet): SheetData => ({ ...b, sheets: b.sheets.map((x, k) => (k === i ? s : x)) });

export function setCells(s: Sheet, list: { r: number; c: number; cell: Cell | undefined }[]): Sheet {
  const rows = { ...s.rows }, touched = new Set<number>();
  for (const { r, c, cell } of list) {
    if (!touched.has(r)) { rows[r] = { ...rows[r] }; touched.add(r); }
    if (cell && (cell.v != null || cell.f != null || cell.s || cell.n)) rows[r][c] = cell; else delete rows[r][c];
  }
  for (const r of touched) if (!Object.keys(rows[r]).length) delete rows[r];
  return { ...s, rows };
}
export function styleIndex(b: SheetData, st: CellStyle): [SheetData, number] {
  const clean = Object.fromEntries(Object.entries(st).filter(([, v]) => v !== undefined && v !== false)) as CellStyle;
  const key = JSON.stringify(clean, Object.keys({ ...clean, t: 0, r: 0, b: 0, l: 0, w: 0, c: 0 }).sort());
  const i = b.styles.findIndex((x) => JSON.stringify(x, Object.keys({ ...x, t: 0, r: 0, b: 0, l: 0, w: 0, c: 0 }).sort()) === key);
  return i >= 0 ? [b, i] : [{ ...b, styles: [...b.styles, clean] }, b.styles.length];
}
export function used(s: Sheet): { r: number; c: number } {
  let r = -1, c = -1;
  for (const k in s.rows) { r = Math.max(r, +k); for (const j in s.rows[k]) c = Math.max(c, +j); }
  for (const m of s.merges) { r = Math.max(r, m.r2); c = Math.max(c, m.c2); }
  return { r, c };
}
export type Rect = Merge;
export const norm = (a: { r: number; c: number }, b: { r: number; c: number }): Rect => ({ r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) });
export const hits = (a: Rect, b: Rect) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
/** Grow a selection until it covers every merge it touches. */
export function cover(s: Sheet, r: Rect): Rect {
  for (let again = true; again; ) {
    again = false;
    for (const m of s.merges) if (hits(m, r) && (m.r1 < r.r1 || m.c1 < r.c1 || m.r2 > r.r2 || m.c2 > r.c2)) { r = { r1: Math.min(r.r1, m.r1), c1: Math.min(r.c1, m.c1), r2: Math.max(r.r2, m.r2), c2: Math.max(r.c2, m.c2) }; again = true; }
  }
  return r;
}
export function applyStyle(b: SheetData, si: number, sel: Rect, patch: Partial<CellStyle> | ((s: CellStyle, r: number, c: number) => CellStyle)): SheetData {
  const s = b.sheets[si], memo = new Map<string, number>(), list: { r: number; c: number; cell: Cell }[] = [], u = used(s);
  // Whole-column/row selections only touch the used area plus a screenful.
  const r2 = sel.r2 - sel.r1 > 5000 ? Math.max(u.r, sel.r1 + 100) : sel.r2, c2 = sel.c2 - sel.c1 > 500 ? Math.max(u.c, 26) : sel.c2;
  for (let r = sel.r1; r <= r2; r++) for (let c = sel.c1; c <= c2; c++) {
    const cell = s.rows[r]?.[c] ?? {}, old = cell.s ?? 0;
    const edge = typeof patch === 'function' ? `${+(r === sel.r1)}${+(r === r2)}${+(c === sel.c1)}${+(c === c2)}` : '';
    const key = old + ':' + edge;
    let n = memo.get(key);
    if (n == null) {
      const o = b.styles[old] ?? {};
      [b, n] = styleIndex(b, typeof patch === 'function' ? patch(o, r, c) : { ...o, ...patch });
      memo.set(key, n);
    }
    list.push({ r, c, cell: { ...cell, s: n } });
  }
  return setSheet(b, si, setCells(b.sheets[si], list));
}

/** Insert (n > 0) or delete (n < 0) whole rows or columns, fixing formulas across the book. */
export function shiftLines(b: SheetData, si: number, axis: 'r' | 'c', at: number, n: number): SheetData {
  const name = b.sheets[si].name, del = n < 0 ? -n : 0;
  const move = (i: number) => (i < at ? i : i < at + del ? -1 : i + n);
  const keyed = <T,>(o: Record<number, T>): Record<number, T> => { const out: Record<number, T> = {}; for (const k in o) { const m = move(+k); if (m >= 0) out[m] = o[k]; } return out; };
  const fix = (s: Sheet): Sheet => {
    let any = false;
    const rows: Sheet['rows'] = {};
    for (const r in s.rows) {
      let row: Row | null = null;
      for (const c in s.rows[r]) { const x = s.rows[r][c]; if (x.f == null) continue; const f = adjustFormula(x.f, s.name, name, axis, at, n); if (f !== x.f) { row ??= { ...s.rows[r] }; row[c] = { ...x, f }; any = true; } }
      rows[r] = row ?? s.rows[r];
    }
    return shiftChartRefs(any ? { ...s, rows } : s, name, axis, at, n);
  };
  const sheets = b.sheets.map(fix), s = sheets[si];
  const a1 = axis === 'r' ? 'r1' : 'c1', a2 = axis === 'r' ? 'r2' : 'c2';
  const merges = s.merges.flatMap((m): Merge[] => {
    if (n > 0) return [{ ...m, [a1]: m[a1] >= at ? m[a1] + n : m[a1], [a2]: m[a2] >= at ? m[a2] + n : m[a2] }];
    const x = m[a1] < at ? m[a1] : Math.max(at, m[a1] - del), y = m[a2] < at ? m[a2] : m[a2] < at + del ? at - 1 : m[a2] - del;
    const q = { ...m, [a1]: x, [a2]: y };
    return y < x || (q.r1 === q.r2 && q.c1 === q.c2) ? [] : [q];
  });
  // Filters, colour rules and limits stay with their cells.
  const lim = (axis === 'r' ? MAXR : MAXC) - 1;
  const rect = <T extends Merge>(m: T): T | null => {
    if (n > 0) return { ...m, [a1]: m[a1] >= at && m[a1] ? m[a1] + n : m[a1], [a2]: m[a2] >= at ? Math.min(lim, m[a2] + n) : m[a2] };
    const x = m[a1] < at ? m[a1] : Math.max(at, m[a1] - del), y = m[a2] === lim || m[a2] < at ? m[a2] : m[a2] < at + del ? at - 1 : m[a2] - del;
    return y < x ? null : { ...m, [a1]: x, [a2]: y };
  };
  const own = (f?: string) => (f == null ? f : adjustFormula(f, name, name, axis, at, n));
  const ruled = <T extends { at: Merge[] }>(l: T[] | undefined, f: (x: T) => T) => l?.flatMap((x) => { const q = x.at.map(rect).filter((y): y is Merge => !!y); return q.length ? [{ ...f(x), at: q }] : []; });
  const filter = s.filter && rect(s.filter);
  if (filter && axis === 'c') filter.cols = keyed(filter.cols);
  const more = { ...(s.filter ? { filter: filter ?? undefined } : {}), ...(s.conds ? { conds: ruled(s.conds, (k) => (k.kind === 'cell' || k.kind === 'formula' ? { ...k, a: own(k.a), b: own(k.b) } : k)) } : {}), ...(s.valids ? { valids: ruled(s.valids, (v) => ({ ...v, a: own(v.a)!, b: own(v.b) })) } : {}) };
  // Charts below or to the right move along with the cells under them.
  const size = (i: number) => (axis === 'r' ? s.rowH[i] ?? DEF_H : s.colW[i] ?? DEF_W), px = (to: number) => { let p = 0; for (let i = 0; i < to; i++) p += size(i); return p; };
  const start = s.charts?.length ? px(at) : 0, gone = s.charts?.length && del ? px(at + del) - start : 0, k = axis === 'r' ? 'y' : 'x';
  const charts = s.charts?.map((c) => (c[k] < start ? c : { ...c, [k]: n > 0 ? c[k] + n * (axis === 'r' ? DEF_H : DEF_W) : Math.max(start, c[k] - gone) }));
  sheets[si] = axis === 'r' ? { ...s, ...more, rows: keyed(s.rows), rowH: keyed(s.rowH), merges, ...(charts ? { charts } : {}) } : { ...s, ...more, rows: Object.fromEntries(Object.entries(s.rows).map(([r, row]) => [r, keyed(row)])), colW: keyed(s.colW), merges, ...(charts ? { charts } : {}) };
  return { ...b, sheets, names: b.names && Object.fromEntries(Object.entries(b.names).map(([k, v]) => [k, adjustFormula(v, '', name, axis, at, n)])) };
}
/** What is left of a block when another is cut out of it. */
export const without = (q: Rect, x: Rect): Rect[] => [
  { ...q, r2: Math.min(q.r2, x.r1 - 1) }, { ...q, r1: Math.max(q.r1, x.r2 + 1) },
  { ...q, r1: Math.max(q.r1, x.r1), r2: Math.min(q.r2, x.r2), c2: Math.min(q.c2, x.c1 - 1) }, { ...q, r1: Math.max(q.r1, x.r1), r2: Math.min(q.r2, x.r2), c1: Math.max(q.c1, x.c2 + 1) },
].filter((p) => p.r1 <= p.r2 && p.c1 <= p.c2);
export function sortRows(b: SheetData, si: number, a: Rect, val: (r: number) => Cell['v'], dir: 1 | -1): SheetData {
  const s = b.sheets[si], order = Array.from({ length: a.r2 - a.r1 + 1 }, (_, i) => a.r1 + i), rank = (v: unknown) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
  order.sort((p, q) => { const x = val(p), y = val(q); if (x == null || y == null) return x == null ? (y == null ? 0 : 1) : -1; return (rank(x) - rank(y) || (typeof x === 'string' ? x.localeCompare(y as string, undefined, { numeric: true }) : +x - +(y as number))) * dir; });
  return setSheet(b, si, setCells(s, order.flatMap((from, i) => Array.from({ length: a.c2 - a.c1 + 1 }, (_, k) => { const c = a.c1 + k, x = s.rows[from]?.[c], r = a.r1 + i; return { r, c, cell: x?.f != null ? { ...x, f: shiftFormula(x.f, r - from, 0) } : x }; }))));
}
/** Drop rows of a block that repeat an earlier one, closing the gaps. Returns how many went. */
export function dedupe(b: SheetData, si: number, q: Rect, text: (r: number, c: number) => string): [SheetData, number] {
  const s = b.sheets[si], seen = new Set<string>(), keep: number[] = [];
  for (let r = q.r1; r <= q.r2; r++) { const k = JSON.stringify(Array.from({ length: q.c2 - q.c1 + 1 }, (_, i) => text(r, q.c1 + i).toLowerCase())); if (!seen.has(k)) { seen.add(k); keep.push(r); } }
  const gone = q.r2 - q.r1 + 1 - keep.length, list: Parameters<typeof setCells>[1] = [];
  if (gone) for (let i = 0; i <= q.r2 - q.r1; i++) for (let c = q.c1; c <= q.c2; c++) { const from = keep[i], x = from == null ? undefined : s.rows[from]?.[c]; list.push({ r: q.r1 + i, c, cell: x?.f != null ? { ...x, f: shiftFormula(x.f, q.r1 + i - from, 0) } : x }); }
  return [gone ? setSheet(b, si, setCells(s, list)) : b, gone];
}
/** A summary of a table on a new sheet, built from formulas so it follows the numbers. */
export function pivot(b: SheetData, si: number, q: Rect, by: number, across: number | null, of: number, fn: 'SUM' | 'COUNT' | 'AVERAGE' | 'MIN' | 'MAX', value: (r: number, c: number) => Cell['v'], text: (r: number, c: number) => string): { sheet: Sheet; wide: number } | string {
  const q1 = "'" + b.sheets[si].name.replace(/'/g, "''") + "'!", col = (c: number) => `${q1}$${colName(c)}$${q.r1 + 2}:$${colName(c)}$${q.r2 + 1}`;
  const uniq = (c: number) => { const m = new Map<string, NonNullable<Cell['v']>>(); for (let r = q.r1 + 1; r <= q.r2; r++) { const v = value(r, c); if (v != null && v !== '' && !m.has(String(v).toLowerCase())) m.set(String(v).toLowerCase(), v); } return [...m.values()].sort((x, y) => (typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true }))); };
  const rows = uniq(by), cols = across == null ? [] : uniq(across), s = newSheet(), f = (r: number, c: number, k: Cell) => { (s.rows[r] ??= {})[c] = k; };
  if (!rows.length) return 'The column to group by is empty.';
  if (cols.length > 200 || rows.length > 5000) return 'There are too many different values to list.';
  // A label may hold a wildcard or a comparison sign, which must be taken literally.
  const is = (ref: string) => `"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(${ref},"~","~~"),"*","~*"),"?","~?")`;
  const cell = (r: number | null, c: number | null) => {
    const on = [...(r == null ? [] : [col(by), is(`$A${r + 1}`)]), ...(c == null ? [] : [col(across!), is(`${colName(c)}$1`)])].join(',');
    return fn === 'COUNT' ? (on ? `COUNTIFS(${on},${col(of)},"<>")` : `COUNTA(${col(of)})`) : on ? `IFERROR(${fn}IFS(${col(of)},${on}),"")` : `${fn}(${col(of)})`;
  };
  f(0, 0, { v: text(q.r1, by) || 'Group' });
  cols.forEach((v, i) => f(0, i + 1, { v }));
  const tc = cols.length + 1, end = rows.length + 1;
  f(0, tc, { v: cols.length ? 'Total' : `${{ SUM: 'Sum', COUNT: 'Count', AVERAGE: 'Average', MIN: 'Smallest', MAX: 'Largest' }[fn]} of ${text(q.r1, of) || colName(of)}` });
  rows.forEach((v, i) => { f(i + 1, 0, { v }); cols.forEach((_, k) => f(i + 1, k + 1, { f: cell(i + 1, k + 1) })); f(i + 1, tc, { f: cell(i + 1, null) }); });
  f(end, 0, { v: 'Total' }); cols.forEach((_, k) => f(end, k + 1, { f: cell(null, k + 1) })); f(end, tc, { f: cell(null, null) });
  s.colW[0] = 140; if (!cols.length) s.colW[1] = 140; s.freeze = { r: 1, c: 1 };
  return { sheet: s, wide: tc };
}
export const DEF_W = 72, DEF_H = 21;
/** Tab-separated text, as spreadsheets put it on the clipboard. */
export function parseTsv(s: string): string[][] {
  const rows: string[][] = [[]];
  s = s.replace(/\n$/, '');
  for (let i = 0; ; ) {
    let v = '';
    if (s[i] === '"') { let j = i + 1; for (; j < s.length; j++) { if (s[j] === '"') { if (s[j + 1] === '"') j++; else break; } v += s[j]; } if (j >= s.length || (s[j + 1] != null && !/[\t\n]/.test(s[j + 1]))) { v = ''; while (i < s.length && s[i] !== '\t' && s[i] !== '\n') v += s[i++]; } else i = j + 1; }
    else while (i < s.length && s[i] !== '\t' && s[i] !== '\n') v += s[i++];
    rows[rows.length - 1].push(v);
    if (i >= s.length) return rows;
    if (s[i++] === '\n') rows.push([]);
  }
}
