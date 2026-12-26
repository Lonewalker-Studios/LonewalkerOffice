import { seriesColor } from '../chart/svg';
import { fontSize, canStack, isPie, refOf, toGrid } from '../chart/model';
import type { Chart, ChartSeries, ChartType, Row, SheetData } from '../types';
import { CT, Pkg, relPath } from './pkg';
import { all, attr, esc, kid, kids, num, parseXml, toXml, XML_HEAD } from './xml';
import { writeXlsx } from './xlsx';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart', A = 'http://schemas.openxmlformats.org/drawingml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const CHART_URI = C;
const NS = `xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${R}"`;

/** Theme colour names to hex, for series that use them. */
export function schemeColors(theme: Document | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  for (const c of kids(theme ? all(theme, 'clrScheme')[0] : null)) out[c.localName] = '#' + (attr(c.firstElementChild, 'lastClr') ?? attr(c.firstElementChild, 'val') ?? '000000').toLowerCase();
  return { ...out, tx1: out.dk1, bg1: out.lt1, tx2: out.dk2, bg2: out.lt2 };
}
const KINDS: Record<string, ChartType> = { barChart: 'column', bar3DChart: 'column', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', bubbleChart: 'scatter' };

/** Null for charts we can't draw honestly (two scales, radar, stock and so on). */
export function readChart(d: Document | undefined, theme: Record<string, string>, size = 10): Chart | null {
  const root = d?.documentElement, ch = kid(root, 'chart'), plot = kid(ch, 'plotArea');
  const groups = kids(plot).filter((e) => /Chart$/.test(e.localName));
  if (!groups.length || groups.some((g) => !KINDS[g.localName]) || kids(plot, 'valAx').length > (KINDS[groups[0].localName] === 'scatter' ? 2 : 1)) return null;
  const kind = (g: Element): ChartType => (KINDS[g.localName] === 'column' && attr(kid(g, 'barDir'), 'val') === 'bar' ? 'bar' : KINDS[g.localName]);
  const types = groups.map(kind), type = types.includes('column') ? 'column' : types[0];
  if (types.some((t) => t !== type && !(type === 'column' && t === 'line'))) return null;
  const color = (sp: Element | null, line: boolean) => { const f = line ? kid(sp, 'ln', 'solidFill') ?? kid(sp, 'solidFill') : kid(sp, 'solidFill') ?? kid(sp, 'ln', 'solidFill'), x = f?.firstElementChild, v = attr(x, 'val') ?? ''; const c = x?.localName === 'srgbClr' ? '#' + v.toLowerCase() : theme[v]; return c && /^#[0-9a-f]{6}$/.test(c) ? c : undefined; };
  const cache = (e: Element | null) => { const s = e?.firstElementChild ?? null, k = kid(s, 'numCache') ?? kid(s, 'strCache') ?? kid(s, 'multiLvlStrCache', 'lvl') ?? s, n = Math.min(5000, num(kid(k, 'ptCount'), 'val') ?? num(kid(s, 'multiLvlStrCache', 'ptCount'), 'val') ?? 0), v: (string | null)[] = Array(n).fill(null); for (const p of kids(k, 'pt')) { const i = num(p, 'idx') ?? 0; if (i < 5000) v[i] = kid(p, 'v')?.textContent ?? null; } return { v: Array.from(v, (x) => x ?? null), f: kid(s, 'f')?.textContent?.trim() || undefined, nf: kid(k, 'formatCode')?.textContent ?? undefined }; };
  const nums = (v: (string | null)[]) => v.map((x) => { const q = x == null || x === '' ? NaN : +x; return Number.isFinite(q) ? q : null; });
  let catRef: string | undefined, cats: string[] = [], nf: string | undefined;
  const series = groups.flatMap((g, gi) => kids(g, 'ser').map((s): ChartSeries & { order: number } => {
    const tx = kid(s, 'tx'), val = cache(kid(s, 'val') ?? kid(s, 'yVal')), cat = cache(kid(s, 'cat')), x = cache(kid(s, 'xVal')), name = kid(tx, 'strRef') ? cache(tx) : { v: [kid(tx, 'v')?.textContent ?? null], f: undefined }, line = types[gi] === 'line';
    if (!cats.length && (cat.v.length || cat.f)) { cats = cat.v.map((q) => q ?? ''); catRef = cat.f; }
    nf ??= val.nf;
    const pts = kids(s, 'dPt').map((p) => [num(kid(p, 'idx'), 'val') ?? 0, color(kid(p, 'spPr'), false)] as const), points = pts.length && isPie(type) ? Array.from({ length: Math.max(...pts.map((p) => p[0])) + 1 }, (_, i) => pts.find((p) => p[0] === i)?.[1] ?? null) : undefined;
    const c = color(kid(s, 'spPr'), line) ?? (type === 'scatter' ? color(kid(s, 'marker', 'spPr'), false) : undefined);
    return { order: num(kid(s, 'order'), 'val') ?? 0, name: name.v.filter(Boolean).join(' '), values: nums(val.v), ...(val.f ? { ref: val.f } : {}), ...(name.f ? { nameRef: name.f } : {}), ...(x.v.some((q) => q != null && Number.isFinite(+q)) ? { xs: nums(x.v), ...(x.f ? { xRef: x.f } : {}) } : {}), ...(c ? { color: c } : {}), ...(points?.some(Boolean) ? { points } : {}), ...(line && type === 'column' ? { line: true } : {}) };
  })).sort((a, b) => a.order - b.order).map(({ order: _o, ...s }) => s);
  if (!series.length) return null;
  const t = kid(ch, 'title'), shown = !['1', 'true'].includes(attr(kid(ch, 'autoTitleDeleted'), 'val') ?? (t ? '0' : '1'));
  const title = t ? (kid(t, 'tx', 'rich') ? all(kid(t, 'tx')!, 'p').map((p) => all(p, 't').map((q) => q.textContent).join('')).join(' ') : kid(t, 'tx', 'strRef') ? cache(kid(t, 'tx')).v.join(' ') : series.length === 1 ? series[0].name : '') : shown && series.length === 1 ? series[0].name : '';
  const g = attr(kid(groups[types.indexOf(type)], 'grouping'), 'val'), sz = num(kid(root, 'txPr', 'p', 'pPr', 'defRPr') ?? all(kid(root, 'txPr') ?? parseXml('<x/>'), 'defRPr')[0], 'sz');
  return {
    type, title, cats, ...(catRef ? { catRef } : {}), series, size: sz ? sz / 100 : size, ...(nf && nf !== 'General' ? { nf } : {}),
    ...(canStack(type) && g === 'stacked' ? { stacked: 'stack' as const } : canStack(type) && g === 'percentStacked' ? { stacked: 'percent' as const } : {}),
    ...(type === 'bar' && attr(kid(plot, 'catAx', 'scaling', 'orientation') ?? kid(plot, 'dateAx', 'scaling', 'orientation'), 'val') !== 'maxMin' ? { up: true } : {}),
  };
}

const solid = (c: string, alpha?: number) => `<a:solidFill><a:srgbClr val="${c.slice(1).toUpperCase()}">${alpha ? `<a:alpha val="${alpha * 1000}"/>` : ''}</a:srgbClr></a:solidFill>`;
const ln = (c: string | null, w = 1) => `<a:ln w="${Math.round(w * 12700)}" cap="rnd">${c ? solid(c) : '<a:noFill/>'}<a:round/></a:ln>`;
const txt = (size: number, color: string, bold = false) => `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${Math.round(size * 100)}" b="${+bold}">${solid(color)}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
const strData = (v: string[]) => `<c:ptCount val="${v.length}"/>${v.map((x, i) => `<c:pt idx="${i}"><c:v>${esc(x)}</c:v></c:pt>`).join('')}`;
const numData = (v: (number | null)[], nf?: string) => `<c:formatCode>${esc(nf ?? 'General')}</c:formatCode><c:ptCount val="${v.length}"/>${v.map((x, i) => (x == null ? '' : `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`)).join('')}`;
const strSrc = (v: string[], ref?: string) => (ref ? `<c:strRef><c:f>${esc(ref)}</c:f><c:strCache>${strData(v)}</c:strCache></c:strRef>` : `<c:strLit>${strData(v)}</c:strLit>`);
const numSrc = (v: (number | null)[], ref?: string, nf?: string) => (ref ? `<c:numRef><c:f>${esc(ref)}</c:f><c:numCache>${numData(v, nf)}</c:numCache></c:numRef>` : `<c:numLit>${numData(v, nf)}</c:numLit>`);
const titleXml = (t: string, size: number) => `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${Math.round(size * 135)}" b="1">${solid('#333333')}</a:defRPr></a:pPr><a:r><a:rPr lang="en-US" sz="${Math.round(size * 135)}" b="1">${solid('#333333')}</a:rPr><a:t>${esc(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;

function chartXml(c: Chart, embed?: string): string {
  const size = fontSize(c), pie = isPie(c.type), xy = c.type === 'scatter', flat = c.type === 'bar', dots = Math.max(...c.series.map((s) => s.values.length)) <= 24;
  const ser = (s: ChartSeries, i: number, as: ChartType) => {
    const col = seriesColor(i, s.color), head = `<c:idx val="${i}"/><c:order val="${i}"/>${s.name || s.nameRef ? `<c:tx>${s.nameRef ? strSrc([s.name], s.nameRef) : `<c:v>${esc(s.name)}</c:v>`}</c:tx>` : ''}`;
    const sp = as === 'line' ? `<c:spPr>${ln(col, 1.75)}</c:spPr>` : as === 'scatter' ? `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>` : as === 'area' ? `<c:spPr>${solid(col, c.stacked ? 80 : 16)}${ln(c.stacked ? '#ffffff' : col, 1.5)}</c:spPr>` : pie ? '' : `<c:spPr>${solid(col)}</c:spPr>`;
    const marker = as === 'line' && !dots ? '<c:marker><c:symbol val="none"/></c:marker>' : as === 'line' || as === 'scatter' ? `<c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>${solid(col)}${ln('#ffffff', 1)}</c:spPr></c:marker>` : '';
    const pts = pie ? s.values.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr>${solid(seriesColor(k, s.points?.[k]))}${ln('#ffffff', 1.5)}</c:spPr></c:dPt>`).join('') : '';
    const labels = pie ? `<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${txt(size, '#1a1a1a')}<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="0"/></c:dLbls>` : '';
    const data = xy ? `${s.xs || s.xRef ? `<c:xVal>${numSrc(s.xs ?? [], s.xRef)}</c:xVal>` : ''}<c:yVal>${numSrc(s.values, s.ref, c.nf)}</c:yVal><c:smooth val="0"/>` : `${c.cats.length || c.catRef ? `<c:cat>${strSrc(c.cats, c.catRef)}</c:cat>` : ''}<c:val>${numSrc(s.values, s.ref, c.nf)}</c:val>${as === 'line' ? '<c:smooth val="0"/>' : ''}`;
    return `<c:ser>${head}${sp}${as === 'column' || as === 'bar' ? '<c:invertIfNegative val="0"/>' : ''}${marker}${pts}${labels}${data}</c:ser>`;
  };
  const group = c.stacked === 'percent' ? 'percentStacked' : c.stacked ? 'stacked' : null, ax = '<c:axId val="111111111"/><c:axId val="222222222"/>', list = c.series.map((s, i) => ({ s, i }));
  const lines = (l: typeof list) => `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${l.map(({ s, i }) => ser(s, i, 'line')).join('')}<c:marker val="1"/>${ax}</c:lineChart>`;
  let body = '';
  if (pie) body = c.type === 'pie' ? `<c:pieChart><c:varyColors val="1"/>${list.map(({ s, i }) => ser(s, i, 'pie')).join('')}<c:firstSliceAng val="0"/></c:pieChart>` : `<c:doughnutChart><c:varyColors val="1"/>${ser(c.series[0], 0, 'doughnut')}<c:firstSliceAng val="0"/><c:holeSize val="58"/></c:doughnutChart>`;
  else if (xy) body = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${list.map(({ s, i }) => ser(s, i, 'scatter')).join('')}${ax}</c:scatterChart>`;
  else if (c.type === 'line') body = lines(list);
  else if (c.type === 'area') body = `<c:areaChart><c:grouping val="${group ?? 'standard'}"/><c:varyColors val="0"/>${list.map(({ s, i }) => ser(s, i, 'area')).join('')}${ax}</c:areaChart>`;
  else {
    const over = c.type === 'column' ? list.filter(({ s }) => s.line) : [], bars = list.filter((x) => !over.includes(x));
    body = (bars.length ? `<c:barChart><c:barDir val="${flat ? 'bar' : 'col'}"/><c:grouping val="${group ?? 'clustered'}"/><c:varyColors val="0"/>${bars.map(({ s, i }) => ser(s, i, c.type)).join('')}<c:gapWidth val="60"/>${group ? '<c:overlap val="100"/>' : '<c:overlap val="-6"/>'}${ax}</c:barChart>` : '') + (over.length ? lines(over) : '');
  }
  const grid = `<c:majorGridlines><c:spPr>${ln('#e3e3e3', 0.75)}</c:spPr></c:majorGridlines>`, turn = flat && !c.up;
  const axis = (id: number, other: number, pos: string, value: boolean) => `<c:${value ? 'valAx' : 'catAx'}><c:axId val="${id}"/><c:scaling><c:orientation val="${!value && turn ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${value ? grid : ''}<c:numFmt formatCode="${esc(!value || id === 111111111 ? 'General' : group === 'percentStacked' ? '0%' : c.nf ?? 'General')}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="${value ? 'nextTo' : 'low'}"/><c:spPr>${ln(value ? null : '#a8a8a8', 0.75)}</c:spPr><c:crossAx val="${other}"/><c:crosses val="${value && turn ? 'max' : 'autoZero'}"/>${value ? `<c:crossBetween val="${xy ? 'midCat' : 'between'}"/>` : '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'}</c:${value ? 'valAx' : 'catAx'}>`;
  const axes = pie ? '' : axis(111111111, 222222222, flat ? 'l' : 'b', xy) + axis(222222222, 111111111, flat ? 'b' : 'l', true);
  return `${XML_HEAD}<c:chartSpace ${NS}><c:date1904 val="0"/><c:roundedCorners val="0"/><c:chart>${c.title ? titleXml(c.title, size) : ''}<c:autoTitleDeleted val="${+!c.title}"/><c:plotArea><c:layout/>${body}${axes}<c:spPr><a:noFill/></c:spPr></c:plotArea>${c.series.length > 1 || pie ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : ''}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr>${solid('#ffffff')}<a:ln><a:noFill/></a:ln></c:spPr>${txt(size, '#666666')}${embed ? `<c:externalData r:id="${embed}"><c:autoUpdate val="0"/></c:externalData>` : ''}</c:chartSpace>`;
}

/** The small workbook that lets Office's own "Edit data" work on charts in documents and slides. */
export function chartBook(c: Chart): Promise<Uint8Array> {
  const rows: Record<number, Row> = {};
  toGrid(c).forEach((r, i) => { rows[i] = {}; r.forEach((v, k) => { if (v != null && v !== '') rows[i][k] = { v }; }); });
  const b: SheetData = { kind: 'sheet', styles: [{}], sheets: [{ id: '1', name: 'Sheet1', rows, colW: {}, rowH: {}, merges: [] }] };
  return writeXlsx(b);
}
/** Point a chart at the rows and columns of its own workbook. */
function ownRefs(c: Chart): Chart {
  const n = Math.max(1, toGrid(c).length - 1), at = (r1: number, k: number, r2: number) => refOf('Sheet1', { r1, c1: k, r2, c2: k });
  return { ...c, ...(c.type === 'scatter' ? {} : { catRef: at(1, 0, n) }), series: c.series.map((s, i) => ({ ...s, nameRef: at(0, i + 1, 0), ref: at(1, i + 1, n), ...(c.type === 'scatter' ? { xRef: at(1, 0, n) } : {}) })) };
}
/** Add a chart part to a package; `book` is embedded so its data can be edited there. */
export function addChart(pkg: Pkg, dir: string, c: Chart, book?: Uint8Array): string {
  const part = pkg.free(`${dir}/charts/chart`, '.xml');
  pkg.set(part, '');
  let rid: string | undefined;
  if (book) {
    const e = pkg.free(`${dir}/embeddings/Microsoft_Excel_Sheet`, '.xlsx');
    pkg.set(e, book); pkg.addExt('xlsx', CT + 'spreadsheetml.sheet');
    rid = pkg.addRel(part, 'package', e);
  }
  pkg.set(part, chartXml(book ? ownRefs(c) : c, rid));
  pkg.addType(part, CT + 'drawingml.chart+xml');
  return part;
}
/** Update a chart that came with the file, changing as little of it as possible. */
export function updateChart(pkg: Pkg, part: string, was: Chart | null, c: Chart) {
  const shape = (x: Chart) => JSON.stringify([x.type, x.stacked, x.up, x.size, x.series.map((s) => [s.line, s.color, s.points, !!s.ref, !!s.nameRef, !!s.xRef]), !!x.catRef]);
  const d = pkg.xml(part);
  if (!d || !was || shape(was) !== shape(c)) return pkg.set(part, chartXml(c));
  const ch = kid(d.documentElement, 'chart')!, plot = kid(ch, 'plotArea')!;
  const bring = (xml: string) => d.importNode(parseXml(`<x ${NS}>${xml}</x>`).documentElement.firstElementChild!, true);
  if (was.title !== c.title) {
    kid(ch, 'title')?.remove();
    if (c.title) ch.insertBefore(bring(titleXml(c.title, fontSize(c))), ch.firstChild);
    let del = kid(ch, 'autoTitleDeleted');
    if (!del) { del = d.createElementNS(C, 'c:autoTitleDeleted'); ch.insertBefore(del, kid(ch, 'pivotFmts') ?? kid(ch, 'view3D') ?? plot); }
    del.setAttribute('val', c.title ? '0' : '1');
  }
  const sers = kids(plot).flatMap((g) => kids(g, 'ser')).sort((a, b) => (num(kid(a, 'order'), 'val') ?? 0) - (num(kid(b, 'order'), 'val') ?? 0));
  const swap = (s: Element, tag: string, xml: string) => { const o = kid(s, tag); if (o) s.replaceChild(bring(`<c:${tag}>${xml}</c:${tag}>`), o); };
  c.series.forEach((s, i) => {
    const e = sers[i], o = was.series[i];
    if (!e || JSON.stringify([s, c.catRef]) === JSON.stringify([o, was.catRef])) return;
    if (s.nameRef) swap(e, 'tx', strSrc([s.name], s.nameRef));
    if (s.ref) swap(e, kid(e, 'yVal') ? 'yVal' : 'val', numSrc(s.values, s.ref, c.nf));
    if (s.xRef) swap(e, 'xVal', numSrc(s.xs ?? [], s.xRef));
    if (c.catRef) swap(e, 'cat', strSrc(c.cats, c.catRef));
  });
  pkg.set(part, XML_HEAD + toXml(d.documentElement));
}
export const chartGraphic = (rid: string) => `<a:graphic xmlns:a="${A}"><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="${rid}"/></a:graphicData></a:graphic>`;
/** The relationship id of the chart inside a drawing, if that is what it holds. */
export const chartRid = (e: Element) => { const g = all(e, 'chart').find((x) => x.namespaceURI === C); return g ? g.getAttributeNS(R, 'id') : null; };
export const setChartRid = (e: Element, rid: string) => { const g = all(e, 'chart').find((x) => x.namespaceURI === C); g?.setAttributeNS(R, 'r:id', rid); };
/** Give a copied slide its own copies of the charts it shows. */
export function cloneCharts(pkg: Pkg, part: string) {
  const d = pkg.xml(relPath(part));
  if (!d) return;
  for (const r of kids(d.documentElement)) {
    const was = pkg.rels(part).find((x) => x.id === attr(r, 'Id') && x.type === 'chart')?.target;
    if (!was || !pkg.has(was)) continue;
    const copy = (from: string) => { const dot = from.lastIndexOf('.'), q = pkg.free(from.slice(0, dot).replace(/\d*$/, ''), from.slice(dot)), type = pkg.typeOf(from); pkg.set(q, pkg.bytes(from)!); if (type) pkg.addType(q, type); return q; };
    const to = copy(was), rd = pkg.xml(relPath(was));
    if (rd) {
      // The workbook and style parts belong to one chart each.
      const own = pkg.rels(was);
      for (const x of kids(rd.documentElement)) { const t = own.find((o) => o.id === attr(x, 'Id')); if (t && !t.external && pkg.has(t.target)) x.setAttribute('Target', '/' + copy(t.target)); }
      pkg.set(relPath(to), rd);
    }
    r.setAttribute('Target', '/' + to);
  }
  pkg.set(relPath(part), d);
}
/** Remove charts that `part` no longer shows, with the data embedded in them. */
export function dropCharts(pkg: Pkg, part: string) {
  const xml = pkg.text(part) ?? '';
  for (const r of pkg.rels(part)) {
    if (r.type !== 'chart' || new RegExp(`:id="${r.id}"`).test(xml)) continue;
    pkg.removeRel(part, r.id);
    // A duplicated slide may still point at the same chart.
    const users = (target: string) => [...pkg.files.keys()].filter((f) => f.endsWith('.rels') && pkg.rels(f.replace('_rels/', '').replace(/\.rels$/, '')).some((x) => x.target === target)).length;
    if (users(r.target)) continue;
    for (const e of pkg.rels(r.target)) if (!e.external && users(e.target) < 2) pkg.delete(e.target);
    pkg.delete(r.target);
  }
}
