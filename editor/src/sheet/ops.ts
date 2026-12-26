import type { Cell, CellStyle, Merge, Row, Sheet, SheetData } from '../types';
import { shiftChartRefs } from '../chart/model';
import { adjustFormula } from './formula';

/** Everything here returns new objects and shares what didn't change, so undo is just keeping the old book. */
export const setSheet = (b: SheetData, i: number, s: Sheet): SheetData => ({ ...b, sheets: b.sheets.map((x, k) => (k === i ? s : x)) });

export function setCells(s: Sheet, list: { r: number; c: number; cell: Cell | undefined }[]): Sheet {
  const rows = { ...s.rows }, touched = new Set<number>();
  for (const { r, c, cell } of list) {
    if (!touched.has(r)) { rows[r] = { ...rows[r] }; touched.add(r); }
    if (cell && (cell.v != null || cell.f != null || cell.s)) rows[r][c] = cell; else delete rows[r][c];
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
  // Charts below or to the right move along with the cells under them.
  const size = (i: number) => (axis === 'r' ? s.rowH[i] ?? DEF_H : s.colW[i] ?? DEF_W), px = (to: number) => { let p = 0; for (let i = 0; i < to; i++) p += size(i); return p; };
  const start = s.charts?.length ? px(at) : 0, gone = s.charts?.length && del ? px(at + del) - start : 0, k = axis === 'r' ? 'y' : 'x';
  const charts = s.charts?.map((c) => (c[k] < start ? c : { ...c, [k]: n > 0 ? c[k] + n * (axis === 'r' ? DEF_H : DEF_W) : Math.max(start, c[k] - gone) }));
  sheets[si] = axis === 'r' ? { ...s, rows: keyed(s.rows), rowH: keyed(s.rowH), merges, ...(charts ? { charts } : {}) } : { ...s, rows: Object.fromEntries(Object.entries(s.rows).map(([r, row]) => [r, keyed(row)])), colW: keyed(s.colW), merges, ...(charts ? { charts } : {}) };
  return { ...b, sheets, names: b.names && Object.fromEntries(Object.entries(b.names).map(([k, v]) => [k, adjustFormula(v, '', name, axis, at, n)])) };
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
