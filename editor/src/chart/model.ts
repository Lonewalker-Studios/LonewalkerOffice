import type { Chart, ChartSeries, ChartType, Merge, Sheet, SheetChart, SheetData } from '../types';
import { a1, adjustFormula, Calc, format, isDateFmt, MAXC, MAXR, parseRange, renameInFormula } from '../sheet/formula';

export const CHART_TYPES: [ChartType, string][] = [['column', 'Column'], ['bar', 'Bar'], ['line', 'Line'], ['area', 'Area'], ['pie', 'Pie'], ['doughnut', 'Doughnut'], ['scatter', 'Scatter']];
export const isPie = (t: ChartType) => t === 'pie' || t === 'doughnut';
/** Text size in points, kept to what every format accepts. */
export const fontSize = (c: Chart) => Math.max(4, Math.min(80, +(c.size ?? 9) || 9));
export const canStack = (t: ChartType) => t === 'column' || t === 'bar' || t === 'area';

/* ---------- charts in spreadsheets: data comes from cells ---------- */

const LIMIT = 2000;
export const quoteSheet = (n: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
export const refOf = (sheet: string, r: Merge) => { const d = (y: number, x: number) => a1(y, x).replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2'); return `${quoteSheet(sheet)}!${d(r.r1, r.c1)}${r.r1 !== r.r2 || r.c1 !== r.c2 ? ':' + d(r.r2, r.c2) : ''}`; };
/** "Sheet1!$A$1:$B$2" to a sheet index and a rectangle. */
export function findRef(ref: string | undefined, b: SheetData, home = 0): { si: number; rect: Merge } | null {
  const m = /^(?:('(?:[^']|'')+'|[^'!(,]+)!)?(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?)$/.exec(ref?.trim() ?? '');
  if (!m) return null;
  const name = m[1]?.replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase(), si = name == null ? home : b.sheets.findIndex((s) => s.name.toLowerCase() === name);
  const rect = parseRange(m[2].replace(/\$/g, '').toUpperCase());
  return si >= 0 && rect && rect.r2 < MAXR && rect.c2 < MAXC ? { si, rect } : null;
}
function cells(ref: string | undefined, b: SheetData, calc: Calc) {
  const f = findRef(ref, b);
  if (!f) return null;
  const { si, rect: q } = f, out: { v: unknown; t: string; nf?: string }[] = [];
  for (let r = q.r1; r <= q.r2 && out.length < LIMIT; r++) for (let c = q.c1; c <= q.c2 && out.length < LIMIT; c++) { const v = calc.get(si, r, c), nf = b.styles[b.sheets[si].rows[r]?.[c]?.s ?? 0]?.nf; out.push({ v, nf, t: v == null ? '' : format(v, nf).text }); }
  return out;
}
/** The chart with its numbers read fresh from the cells. */
export function resolveChart(c: Chart, b: SheetData, calc: Calc): Chart {
  const nums = (ref?: string) => cells(ref, b, calc)?.map((x) => (typeof x.v === 'number' ? x.v : null));
  const cats = cells(c.catRef, b, calc)?.map((x) => x.t);
  const nf = cells(c.series[0]?.ref, b, calc)?.find((x) => typeof x.v === 'number')?.nf;
  return { ...c, ...(cats ? { cats } : {}), ...(nf ? { nf } : {}), series: c.series.map((s) => ({ ...s, values: nums(s.ref) ?? s.values, ...(s.xRef ? { xs: nums(s.xRef) ?? s.xs } : {}), name: cells(s.nameRef, b, calc)?.map((x) => x.t).join(' ') ?? s.name })) };
}
/** The block of filled cells around one cell. */
export function region(s: Sheet, r: number, c: number): Merge {
  const has = (y: number, x: number) => { const q = s.rows[y]?.[x]; return !!q && (q.v != null || q.f != null); };
  const q = { r1: r, c1: c, r2: r, c2: c };
  for (let again = true; again; ) {
    again = false;
    const row = (y: number) => { for (let x = q.c1 - 1; x <= q.c2 + 1; x++) if (has(y, x)) return true; return false; }, col = (x: number) => { for (let y = q.r1 - 1; y <= q.r2 + 1; y++) if (has(y, x)) return true; return false; };
    if (q.r1 > 0 && row(q.r1 - 1)) { q.r1--; again = true; }
    if (row(q.r2 + 1)) { q.r2++; again = true; }
    if (q.c1 > 0 && col(q.c1 - 1)) { q.c1--; again = true; }
    if (col(q.c2 + 1)) { q.c2++; again = true; }
  }
  // Drop an empty edge picked up around a blank starting cell.
  const rowHas = (y: number) => { for (let x = q.c1; x <= q.c2; x++) if (has(y, x)) return true; return false; }, colHas = (x: number) => { for (let y = q.r1; y <= q.r2; y++) if (has(y, x)) return true; return false; };
  while (q.r1 < q.r2 && !rowHas(q.r1)) q.r1++; while (q.r2 > q.r1 && !rowHas(q.r2)) q.r2--;
  while (q.c1 < q.c2 && !colHas(q.c1)) q.c1++; while (q.c2 > q.c1 && !colHas(q.c2)) q.c2--;
  return q;
}
/** Work out labels and series from a rectangle of cells, the way spreadsheets usually do. Null if it holds no numbers. */
export function chartFromRange(type: ChartType, b: SheetData, calc: Calc, si: number, q: Merge): Chart | null {
  const s = b.sheets[si], at = (r: number, c: number) => calc.get(si, r, c), num = (r: number, c: number) => typeof at(r, c) === 'number', date = (r: number, c: number) => num(r, c) && isDateFmt(b.styles[s.rows[r]?.[c]?.s ?? 0]?.nf);
  const R = q.r2 - q.r1 + 1, C = q.c2 - q.c1 + 1, range = (n: number, f: (i: number) => boolean) => Array.from({ length: Math.min(n, 200) }, (_, i) => i).some(f);
  if (!range(R, (i) => range(C, (k) => num(q.r1 + i, q.c1 + k)))) return null;
  const corner = R > 1 && C > 1 && at(q.r1, q.c1) == null;
  const words = (r: number, c: number) => { const v = at(r, c); return v != null && (typeof v !== 'number' || date(r, c)); };
  // A heading row or column holds text or dates, or anything at all next to an empty corner.
  const head = R > 1 && (corner || range(C - (C > 1 ? 1 : 0), (k) => words(q.r1, q.c1 + k + (C > 1 ? 1 : 0))));
  const side = C > 1 && (corner || range(R - (head ? 1 : 0), (k) => words(q.r1 + k + (head ? 1 : 0), q.c1)));
  const d = { r1: q.r1 + +head, c1: q.c1 + +side, r2: q.r2, c2: q.c2 }, ref = (r1: number, c1: number, r2: number, c2: number) => refOf(s.name, { r1, c1, r2, c2 });
  const down = d.r2 - d.r1 >= d.c2 - d.c1 || (type === 'scatter' && d.c2 > d.c1), series: ChartSeries[] = [];
  let catRef: string | undefined;
  if (down) {
    const xy = type === 'scatter' && !side && d.c2 > d.c1, first = d.c1 + +xy;
    for (let c = first; c <= Math.min(d.c2, first + 254); c++) series.push({ name: '', values: [], ref: ref(d.r1, c, d.r2, c), ...(head ? { nameRef: ref(q.r1, c, q.r1, c) } : {}), ...(xy ? { xRef: ref(d.r1, d.c1, d.r2, d.c1) } : type === 'scatter' && side && date(d.r1, q.c1) ? { xRef: ref(d.r1, q.c1, d.r2, q.c1) } : {}) });
    if (side) catRef = ref(d.r1, q.c1, d.r2, q.c1);
  } else {
    for (let r = d.r1; r <= Math.min(d.r2, d.r1 + 254); r++) series.push({ name: '', values: [], ref: ref(r, d.c1, r, d.c2), ...(side ? { nameRef: ref(r, q.c1, r, q.c1) } : {}) });
    if (head) catRef = ref(q.r1, d.c1, q.r1, d.c2);
  }
  const c = resolveChart({ type, title: '', cats: [], ...(catRef ? { catRef } : {}), series }, b, calc);
  if (isPie(type)) c.series.length = 1; // a pie shows one set of numbers
  c.series.forEach((x, i) => { if (!x.nameRef) x.name = `Series ${i + 1}`; });
  return { ...c, title: c.series.length === 1 && c.series[0].nameRef ? c.series[0].name : '' };
}
/** The rectangle a chart was made from, if its parts still line up. */
export function chartRange(c: Chart, b: SheetData): { si: number; rect: Merge } | null {
  const all = [c.catRef, ...c.series.flatMap((s) => [s.ref, s.nameRef, s.xRef])].filter(Boolean).map((r) => findRef(r, b));
  if (!all.length || all.some((x) => !x || x.si !== all[0]!.si)) return null;
  return { si: all[0]!.si, rect: all.reduce((q, x) => ({ r1: Math.min(q.r1, x!.rect.r1), c1: Math.min(q.c1, x!.rect.c1), r2: Math.max(q.r2, x!.rect.r2), c2: Math.max(q.c2, x!.rect.c2) }), all[0]!.rect) };
}
const mapRefs = (s: Sheet, f: (ref: string) => string): Sheet => {
  if (!s.charts?.length) return s;
  let any = false;
  const g = (r?: string) => { if (!r) return r; const n = f(r); if (n !== r) any = true; return n; };
  const charts = s.charts.map((x): SheetChart => (x.chart ? { ...x, chart: { ...x.chart, ...(x.chart.catRef ? { catRef: g(x.chart.catRef) } : {}), series: x.chart.series.map((q) => ({ ...q, ...(q.ref ? { ref: g(q.ref) } : {}), ...(q.nameRef ? { nameRef: g(q.nameRef) } : {}), ...(q.xRef ? { xRef: g(q.xRef) } : {}) })) } } : x));
  return any ? { ...s, charts } : s;
};
export const shiftChartRefs = (s: Sheet, sheet: string, axis: 'r' | 'c', at: number, n: number) => mapRefs(s, (f) => adjustFormula(f, s.name, sheet, axis, at, n));
export const renameChartRefs = (s: Sheet, from: string, to: string) => mapRefs(s, (f) => renameInFormula(f, from, to));

/* ---------- charts in documents and slides: a little table of their own ---------- */

export const sampleChart = (type: ChartType, size: number): Chart => (type === 'scatter'
  ? { type, title: '', cats: [], size, series: [{ name: 'Series 1', xs: [1, 2, 3, 4, 5], values: [2, 3.5, 3, 5, 6.5] }] }
  : { type, title: '', cats: ['First', 'Second', 'Third', 'Fourth'], size, series: isPie(type) ? [{ name: 'Share', values: [40, 30, 20, 10] }] : [{ name: 'Series 1', values: [4, 2.5, 3.5, 4.5] }, { name: 'Series 2', values: [2.4, 4.4, 1.8, 2.8] }] });
export type GridCell = string | number | null;
export function toGrid(c: Chart): GridCell[][] {
  const n = Math.max(c.cats.length, ...c.series.map((s) => s.values.length), 0), xy = c.type === 'scatter', xs = c.series.find((s) => s.xs)?.xs;
  return [[xy ? 'X' : '', ...c.series.map((s) => s.name)], ...Array.from({ length: n }, (_, i) => [xy ? xs?.[i] ?? i + 1 : c.cats[i] ?? '', ...c.series.map((s) => s.values[i] ?? null)])];
}
export function fromGrid(c: Chart, g: GridCell[][]): Chart {
  const n = (v: GridCell) => (typeof v === 'number' ? v : null), xy = c.type === 'scatter', rows = g.slice(1);
  return {
    ...c, cats: xy ? [] : rows.map((r) => String(r[0] ?? '')),
    series: (g[0] ?? []).slice(1).map((name, i) => { const { xs: _x, ...old } = c.series[i] ?? {}; return { ...old, name: String(name ?? ''), values: rows.map((r) => n(r[i + 1] ?? null)), ...(xy ? { xs: rows.map((r) => n(r[0])) } : {}) }; }),
  };
}
/** A chart from outside (the clipboard), or null if it isn't one. */
export function cleanChart(x: any): Chart | null {
  if (!x || !CHART_TYPES.some((t) => t[0] === x.type) || !Array.isArray(x.series) || !x.series.length) return null;
  const nums = (a: any) => (Array.isArray(a) ? a.slice(0, LIMIT).map((v) => (typeof v === 'number' && Number.isFinite(v) ? v : null)) : []);
  return {
    type: x.type, title: String(x.title ?? ''), cats: Array.isArray(x.cats) ? x.cats.slice(0, LIMIT).map(String) : [], ...(+x.size > 0 ? { size: +x.size } : {}), ...(x.stacked === 'stack' || x.stacked === 'percent' ? { stacked: x.stacked } : {}), ...(typeof x.nf === 'string' ? { nf: x.nf } : {}),
    series: x.series.slice(0, 255).map((s: any) => ({ name: String(s?.name ?? ''), values: nums(s?.values), ...(s?.xs ? { xs: nums(s.xs) } : {}), ...(s?.line ? { line: true } : {}), ...(typeof s?.color === 'string' ? { color: s.color } : {}) })),
  };
}
/** What a chart says, for screen readers and formats without charts. */
export const chartLabel = (c: Chart) => `${CHART_TYPES.find((t) => t[0] === c.type)?.[1] ?? ''} chart${c.title ? ': ' + c.title : ''}`;
