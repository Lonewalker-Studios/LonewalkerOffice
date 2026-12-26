import { mkdirSync, readFileSync, writeFileSync } from 'fs';
import JSZip from 'jszip';
import { expect, test, vi } from 'vitest';
import { chartFromRange, fromGrid, region, resolveChart, sampleChart, toGrid, CHART_TYPES } from '../src/chart/model';
import { chartSvg } from '../src/chart/svg';
import { openFile, saveFile } from '../src/formats';
import { Calc } from '../src/sheet/formula';
import { setCells, shiftLines } from '../src/sheet/ops';
import { newBook, newDoc, newSlide, newSlides, uid, type Chart, type DocData, type Node, type SheetData, type SlidesData } from '../src/types';

const OUT = process.env.OUT;
if (OUT) mkdirSync(OUT, { recursive: true });
const fx = (f: string) => new Uint8Array(readFileSync('test/fixtures/' + f));
const save = async (data: any, ext: string, tag: string, origin?: any) => { const b = await saveFile({ name: tag, data, lossy: [], origin }, ext); if (OUT) writeFileSync(`${OUT}/${tag}.${ext}`, b); return openFile(`${tag}.${ext}`, b); };
const cells = (rows: unknown[][]): SheetData => { const b = newBook(); b.sheets[0] = setCells(b.sheets[0], rows.flatMap((r, y) => r.map((v, x) => ({ r: y, c: x, cell: v == null ? undefined : { v: v as any } })))); return b; };
const DATA = [['Month', 'Sales & <more>', 'Cost'], ['Jan', 120, 80], ['Feb', 150, 95], ['Mar', 90, -20], ['Apr', 210, 130]];
const core = (c: Chart) => ({ type: c.type, title: c.title, cats: c.type === 'scatter' ? [] : c.cats, stacked: c.stacked, series: c.series.map((s) => ({ name: s.name, values: s.values, xs: s.xs })) });
const styles = [...CHART_TYPES.map(([type]) => ({ type })), { type: 'column', stacked: 'stack' }, { type: 'bar', stacked: 'percent' }, { type: 'area', stacked: 'stack' }] as { type: Chart['type']; stacked?: Chart['stacked'] }[];
function book(): SheetData {
  const b = cells(DATA), calc = new Calc(b), s = b.sheets[0];
  s.charts = styles.map(({ type, stacked }, i) => ({ id: uid(), x: 330 + (i % 3) * 500, y: 10 + Math.floor(i / 3) * 310, w: 480, h: 290, chart: { ...chartFromRange(type, b, calc, 0, region(s, 1, 1))!, title: `A ${type} & "title"`, ...(stacked ? { stacked } : {}) } }));
  return b;
}

test('reads labels, series and refs from a block of cells', () => {
  const b = cells(DATA), c = chartFromRange('column', b, new Calc(b), 0, region(b.sheets[0], 2, 1))!;
  expect(c).toMatchObject({ cats: ['Jan', 'Feb', 'Mar', 'Apr'], catRef: 'Sheet1!$A$2:$A$5', series: [{ name: 'Sales & <more>', ref: 'Sheet1!$B$2:$B$5', nameRef: 'Sheet1!$B$1', values: [120, 150, 90, 210] }, { name: 'Cost' }] });
  const wide = cells([[null, 2021, 2022, 2023], ['North', 1, 2, 3], ['South', 4, 5, 6]]);
  expect(chartFromRange('line', wide, new Calc(wide), 0, { r1: 0, c1: 0, r2: 2, c2: 3 })).toMatchObject({ cats: ['2021', '2022', '2023'], series: [{ name: 'North', values: [1, 2, 3] }, { name: 'South' }] });
  const xy = cells([['x', 'y'], [1, 10], [2, 20], [5, 15]]);
  expect(chartFromRange('scatter', xy, new Calc(xy), 0, { r1: 0, c1: 0, r2: 3, c2: 1 })!.series).toMatchObject([{ name: 'y', xs: [1, 2, 5], values: [10, 20, 15] }]);
  const only = cells([[5], [6], [7]]);
  expect(chartFromRange('column', only, new Calc(only), 0, { r1: 0, c1: 0, r2: 2, c2: 0 })!.series[0].values).toEqual([5, 6, 7]);
  expect(chartFromRange('pie', cells([['a']]), new Calc(cells([['a']])), 0, { r1: 0, c1: 0, r2: 0, c2: 0 })).toBeNull();
});
test('charts follow their cells when rows are inserted, and show new numbers', () => {
  let b = book();
  b = shiftLines(b, 0, 'r', 0, 2);
  const c = b.sheets[0].charts![0];
  expect(c.chart!.series[0].ref).toBe('Sheet1!$B$4:$B$7');
  expect(c.y).toBe(10 + 2 * 21);
  b.sheets[0] = setCells(b.sheets[0], [{ r: 3, c: 1, cell: { v: 999 } }]);
  expect(resolveChart(c.chart!, b, new Calc(b)).series[0].values[0]).toBe(999);
});
test('every kind of chart draws, whatever the numbers', () => {
  const nasty: Chart[] = styles.flatMap(({ type, stacked }) => [[], [null], [0, 0], [-5, 5, null, 1e12], [1e-9], Array(300).fill(3), [NaN as any, 'x' as any, 4]].map((values) => ({ type, stacked, title: '<script>', cats: ['"><img>'], series: [{ name: '</text>', values, color: '"><b>' }, { name: 'b', values: [1, 2] }] })));
  for (const c of nasty) { const s = chartSvg(c, 400, 240); expect(s).not.toMatch(/NaN|Infinity|undefined|<script|<img|<b>/); new DOMParser().parseFromString(s, 'image/svg+xml').querySelectorAll('parsererror').forEach(() => { throw new Error('bad svg ' + JSON.stringify(c)); }); }
  if (OUT) writeFileSync(`${OUT}/charts.html`, `<body style="margin:0;background:#dde">${book().sheets[0].charts!.map((c) => `<span style="display:inline-block;margin:6px">${chartSvg({ ...c.chart!, size: 9 }, 480, 290)}</span>`).join('')}<span style="display:inline-block;margin:6px">${chartSvg({ type: 'column', title: 'Ten long names, millions', cats: Array.from({ length: 10 }, (_, i) => 'Department number ' + i), series: [{ name: 'Big', values: Array.from({ length: 10 }, (_, i) => (i + 1) * 1234567) }, { name: 'Target', line: true, values: Array(10).fill(9e6) }] }, 480, 290)}</span><span style="display:inline-block;margin:6px">${chartSvg({ type: 'line', title: '', cats: Array.from({ length: 60 }, (_, i) => 'Day ' + i), series: Array.from({ length: 9 }, (_, k) => ({ name: 'Series ' + k, values: Array.from({ length: 60 }, (_, i) => 50 + k * 8 + Math.sin(i / 6 + k) * 12) })) }, 480, 290)}</span></body>`);
});
for (const ext of ['xlsx', 'ods', 'fods', 'lop']) test(`charts on a sheet survive .${ext}`, async () => {
  const b = book(), q = await save(b, ext, 'charts');
  const got = (q.data as SheetData).sheets[0].charts!;
  expect(got.map((c) => core(c.chart!))).toEqual(b.sheets[0].charts!.map((c) => core(c.chart!)));
  got.forEach((c, i) => { const o = b.sheets[0].charts![i]; for (const k of ['x', 'y', 'w', 'h'] as const) expect(Math.abs(c[k] - o[k])).toBeLessThan(2); expect(c.chart!.series[0].ref).toBe('Sheet1!$B$2:$B$5'); expect(c.chart!.catRef ?? c.chart!.series[0].xRef ?? 'Sheet1!$A$2:$A$5').toBe('Sheet1!$A$2:$A$5'); });
});
test('charts from an Excel file: untouched ones stay as they were, edited, moved and deleted ones follow', async () => {
  const p = await openFile('x.xlsx', fx('x.xlsx')), d = p.data as SheetData, si = d.sheets.findIndex((s) => s.charts?.length), c = d.sheets[si].charts![0];
  expect(c.chart!.series[0].values.filter((v) => v != null).length).toBeGreaterThan(0);
  const part = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file(c.part!)?.async('string');
  const same = await saveFile(p, 'xlsx');
  expect(await part(same)).toBe(await part(fx('x.xlsx')));
  const change = (f: (x: typeof c) => any[]) => ({ ...d, sheets: d.sheets.map((s, i) => (i === si ? { ...s, charts: f(c) } : s)) });
  const moved = await save(change((x) => [{ ...x, x: x.x + 50, chart: { ...x.chart!, title: 'New name' } }, { id: 'n', x: 5, y: 400, w: 300, h: 200, chart: { ...x.chart!, type: 'line' } }]), 'xlsx', 'chart-edited', p.origin);
  const now = (moved.data as SheetData).sheets[si].charts!;
  expect(now).toHaveLength(2);
  expect(Math.abs(now[0].x - c.x - 50)).toBeLessThan(2);
  expect(now[0].chart!.title).toBe('New name');
  expect(now[1].chart!.type).toBe('line');
  const none = await save(change(() => []), 'xlsx', 'chart-deleted', p.origin);
  expect((none.data as SheetData).sheets[si].charts ?? []).toHaveLength(0);
  expect(Object.keys((await JSZip.loadAsync(none.origin!.bytes)).files).some((f) => /charts\/chart/.test(f))).toBe(false);
});
const own = (type: Chart['type'], stacked?: Chart['stacked']): Chart => ({ ...sampleChart(type, 10), title: 'Own ' + type, ...(stacked ? { stacked } : {}) });
for (const ext of ['docx', 'odt', 'fodt']) test(`charts in a document survive .${ext}`, async () => {
  const list = styles.map((s) => own(s.type, s.stacked)), node = (chart: Chart): Node => ({ type: 'paragraph', content: [{ type: 'chart', attrs: { chart, width: 480, height: 280 } }] });
  const d: DocData = { ...newDoc(), body: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Before' }] }, ...list.map(node)] } };
  const p = await save(d, ext, 'doc-charts'), find = (n: Node): Node[] => (n.type === 'chart' ? [n] : (n.content ?? []).flatMap(find)), got = find((p.data as DocData).body);
  expect(got.map((n) => core(n.attrs!.chart))).toEqual(list.map(core));
  expect(got[0].attrs).toMatchObject({ width: 480, height: 280 });
  if (ext !== 'docx') return;
  // Edit one, duplicate one, delete the rest.
  got[0].attrs!.chart = { ...got[0].attrs!.chart, title: 'Changed', series: [{ name: 'Only', values: [7, 8, 9, 10] }] };
  const e = await save({ ...(p.data as DocData), body: { type: 'doc', content: [got[0], got[1], got[1]].map((n) => ({ type: 'paragraph', content: [n] })) } }, 'docx', 'doc-charts-edited', p.origin), g2 = find((e.data as DocData).body);
  expect(g2.map((n) => n.attrs!.chart.title)).toEqual(['Changed', 'Own bar', 'Own bar']);
  const files = Object.keys((await JSZip.loadAsync(e.origin!.bytes)).files);
  expect(files.filter((f) => /charts\/chart\d+\.xml$/.test(f))).toHaveLength(3);
  expect(files.filter((f) => /embeddings\/.+/.test(f))).toHaveLength(3);
});
for (const ext of ['pptx', 'odp', 'fodp']) test(`charts on slides survive .${ext}`, async () => {
  const d: SlidesData = { ...newSlides(), slides: styles.map((s) => ({ ...newSlide('blank'), els: [{ id: uid(), type: 'chart' as const, x: 100, y: 80, w: 900, h: 500, chart: { ...own(s.type, s.stacked), size: 16 } }] })) };
  const p = await save(d, ext, 'slide-charts'), got = p.data as SlidesData;
  expect(got.slides.map((s) => core(s.els[0].chart!))).toEqual(d.slides.map((s) => core(s.els[0].chart!)));
  expect(got.slides[0].els[0]).toMatchObject({ x: 100, y: 80, w: 900, h: 500 });
  if (ext !== 'pptx') return;
  const s0 = got.slides[0], e = s0.els[0];
  const q = await save({ ...got, slides: [{ ...s0, els: [{ ...e, x: 10, chart: { ...e.chart!, title: 'Changed' } }, { ...e, id: uid(), y: 300 }] }, got.slides[1], { ...got.slides[1], id: uid() }] }, 'pptx', 'slide-charts-edited', p.origin), z = await JSZip.loadAsync(q.origin!.bytes);
  expect((q.data as SlidesData).slides.map((s) => s.els.map((x) => x.chart!.title))).toEqual([['Changed', 'Own column'], ['Own bar'], ['Own bar']]);
  expect(Object.keys(z.files).filter((f) => /charts\/chart\d+\.xml$/.test(f))).toHaveLength(4);
});
test('charts become words or pictures where charts are impossible', async () => {
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null); // as in a browser that can't draw
  const d: DocData = { ...newDoc(), body: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'chart', attrs: { chart: own('pie'), width: 400, height: 240 } }] }] } }, text = async (e: string) => new TextDecoder().decode(await saveFile({ name: 'x', data: d, lossy: [] }, e));
  expect(await text('txt')).toContain('Own pie');
  expect(await text('rtf')).toContain('Own pie');
  expect(await text('html')).toContain('<svg');
  vi.restoreAllMocks();
});
test('charts made by Excel in .ods come over at their real text size', async () => {
  const p = await openFile('x.ods', fx('x.ods')), c = (p.data as SheetData).sheets[0].charts![0].chart!;
  expect(c.size).toBe(10);
  const x = await save(p.data, 'xlsx', 'ods-chart');
  expect(x.origin && (await (await JSZip.loadAsync(x.origin.bytes)).file('xl/charts/chart1.xml')!.async('string'))).toContain('sz="1000"');
});
test('the data table round-trips', () => { for (const [t] of CHART_TYPES) { const c = sampleChart(t, 9); expect(fromGrid(c, toGrid(c))).toEqual(c); } });
