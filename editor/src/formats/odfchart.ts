import { seriesColor } from '../chart/svg';
import { canStack, fontSize, isPie, quoteSheet, toGrid } from '../chart/model';
import { colName } from '../sheet/formula';
import type { Chart, ChartSeries, ChartType } from '../types';
import { len } from './odf';
import { all, attr, esc, kid, kids, num, round } from './xml';

const CLASS: Record<ChartType, string> = { column: 'bar', bar: 'bar', line: 'line', area: 'area', pie: 'circle', doughnut: 'ring', scatter: 'scatter' };
/** Sheet1!$A$1:$B$2 to Sheet1.$A$1:.$B$2, the short form both office suites read. */
const toOdf = (ref: string) => { const m = /^(.*)!([^!:]+)(?::([^!:]+))?$/.exec(ref); return m ? `${m[1]}.${m[2]}${m[3] ? `:.${m[3]}` : ''}` : ref; };
const REF = /^\$?('(?:[^']|'')+'|[^.']+)?\.(\$?[A-Z]+\$?\d+)(?::(?:\$?(?:'(?:[^']|'')+'|[^.']+)?\.)?(\$?[A-Z]+\$?\d+))?$/;

export function odfChartBody(c: Chart, w: number, h: number): string {
  const pt = (px: number) => `${round(px * 0.75)}pt`, size = fontSize(c), own = !c.series.some((s) => s.ref), styles: string[] = [];
  const st = (props: string) => { styles.push(`<style:style style:name="ch${styles.length + 1}" style:family="chart">${props}</style:style>`); return `chart:style-name="ch${styles.length}"`; };
  const text = (sz: number, b = false, col = '#666666') => `<style:text-properties fo:font-size="${round(sz, 1)}pt" fo:color="${col}"${b ? ' fo:font-weight="bold"' : ''}/>`;
  const grid = toGrid(c), n = grid.length - 1, at = (k: number, a: number, z = a) => `local-table.$${colName(k)}$${a + 1}${z !== a ? `:.$${colName(k)}$${z + 1}` : ''}`;
  const cat = own ? at(0, 1, n) : c.catRef && toOdf(c.catRef), pie = isPie(c.type), xy = c.type === 'scatter', cls = (s: ChartSeries) => `chart:class="chart:${s.line && c.type === 'column' ? 'line' : CLASS[c.type]}"`;
  const wash = c.stacked ? 80 : 16;
  const series = (c.type === 'doughnut' ? c.series.slice(0, 1) : c.series).map((s, i) => {
    const col = seriesColor(i, s.color), line = c.type === 'line' || !!s.line;
    const look = line ? `<style:chart-properties chart:symbol-type="named-symbol" chart:symbol-name="circle" chart:symbol-width="5pt" chart:symbol-height="5pt"/><style:graphic-properties draw:stroke="solid" svg:stroke-width="1.75pt" svg:stroke-color="${col}" draw:fill-color="${col}"/>` : xy ? `<style:chart-properties chart:symbol-type="named-symbol" chart:symbol-name="circle" chart:symbol-width="6pt" chart:symbol-height="6pt"/><style:graphic-properties draw:stroke="none" draw:fill-color="${col}"/>` : `<style:graphic-properties draw:fill="solid" draw:fill-color="${col}"${c.type === 'area' ? ` draw:opacity="${wash}%" draw:stroke="solid" svg:stroke-color="${c.stacked ? '#ffffff' : col}"` : ' draw:stroke="none"'}/>`;
    const pts = pie ? s.values.map((_, k) => `<chart:data-point ${st(`<style:graphic-properties draw:fill="solid" draw:fill-color="${seriesColor(k, s.points?.[k])}" draw:stroke="solid" svg:stroke-color="#ffffff" svg:stroke-width="1.5pt"/>`)}/>`).join('') : `<chart:data-point chart:repeated="${Math.max(1, s.values.length)}"/>`;
    const x = xy ? (own ? at(0, 1, n) : s.xRef && toOdf(s.xRef)) : null;
    return `<chart:series ${st(pie ? '<style:chart-properties chart:data-label-number="percentage"/>' : look)} chart:values-cell-range-address="${esc(own ? at(i + 1, 1, n) : toOdf(s.ref ?? ''))}"${own || s.nameRef ? ` chart:label-cell-address="${esc(own ? at(i + 1, 0) : toOdf(s.nameRef!))}"` : ''} ${cls(s)}>${x ? `<chart:domain table:cell-range-address="${esc(x)}"/>` : ''}${pts}</chart:series>`;
  }).join('');
  const cell = (v: string | number | null) => (typeof v === 'number' ? `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>` : v == null ? '<table:table-cell office:value-type="float" office:value="NaN"><text:p>NaN</text:p></table:table-cell>' : `<table:table-cell office:value-type="string"><text:p>${esc(v)}</text:p></table:table-cell>`);
  const table = `<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated="${Math.max(1, c.series.length)}"/></table:table-columns><table:table-header-rows><table:table-row>${grid[0].map((v, i) => (i ? cell(String(v ?? '')) : '<table:table-cell><text:p/></table:table-cell>')).join('')}</table:table-row></table:table-header-rows><table:table-rows>${grid.slice(1).map((r) => `<table:table-row>${r.map(cell).join('')}</table:table-row>`).join('')}</table:table-rows></table:table>`;
  const axis = (dim: 'x' | 'y', inner: string) => `<chart:axis chart:dimension="${dim}" chart:name="primary-${dim}" ${st(`<style:chart-properties chart:display-label="true" chart:tick-marks-major-inner="false" chart:tick-marks-major-outer="false"${dim === 'x' && c.type === 'bar' && !c.up ? ' chart:reverse-direction="true"' : ''}/><style:graphic-properties draw:stroke="${dim === 'x' ? 'solid' : 'none'}" svg:stroke-color="#a8a8a8"/>${text(size)}`)}>${inner}</chart:axis>`;
  const plot = `<chart:plot-area ${st(`<style:chart-properties chart:vertical="${c.type === 'bar'}"${c.stacked === 'percent' ? ' chart:percentage="true"' : c.stacked ? ' chart:stacked="true"' : ''} chart:include-hidden-cells="false" chart:treat-empty-cells="leave-gap"${pie ? ' chart:angle-offset="90"' : ''}/>`)} chart:data-source-has-labels="both">${axis('x', cat && !xy ? `<chart:categories table:cell-range-address="${esc(cat)}"/>` : '')}${axis('y', pie ? '' : `<chart:grid ${st('<style:graphic-properties draw:stroke="solid" svg:stroke-color="#e3e3e3"/>')} chart:class="major"/>`)}${series}</chart:plot-area>`;
  const body = `<office:body><office:chart><chart:chart svg:width="${pt(w)}" svg:height="${pt(h)}" xlink:href="${own ? '.' : '..'}" xlink:type="simple" chart:class="chart:${CLASS[c.type]}" ${st('<style:graphic-properties draw:fill="solid" draw:fill-color="#ffffff" draw:stroke="none"/>')}>${c.title ? `<chart:title ${st(text(size * 1.35, true, '#333333'))}><text:p>${esc(c.title)}</text:p></chart:title>` : ''}${c.series.length > 1 || pie ? `<chart:legend chart:legend-position="bottom" ${st(text(size))}/>` : ''}${plot}${table}</chart:chart></office:chart></office:body>`;
  return `<office:automatic-styles>${styles.join('')}</office:automatic-styles>${body}`;
}

/** `book` keeps references to the sheet the chart sits on; elsewhere the chart owns its numbers. */
export function readOdfChart(root: Element | undefined, book: boolean): Chart | null {
  const ch = root && all(root, 'chart').find((e) => attr(e, 'class')), plot = ch && kid(ch, 'plot-area');
  if (!ch || !plot) return null;
  const style = (e: Element | null) => all(root!, 'style').find((s) => attr(s, 'name') === attr(e, 'style-name')) ?? null, props = (e: Element | null) => kid(style(e), 'chart-properties');
  const cls = attr(ch, 'class')!.replace(/^.*:/, ''), P = props(plot), yes = (n: string) => attr(P, n) === 'true';
  const type = cls === 'bar' ? (yes('vertical') ? 'bar' : 'column') : (Object.keys(CLASS) as ChartType[]).find((t) => CLASS[t] === cls && t !== 'bar' && t !== 'column');
  if (!type || kids(plot, 'axis').some((a) => attr(a, 'name') === 'secondary-y')) return null;
  const rows: (string | number | null)[][] = [], lt = kid(ch, 'table');
  for (const r of lt ? all(lt, 'table-row') : []) {
    const row: (string | number | null)[] = [];
    for (const c of kids(r)) { const v = attr(c, 'value-type') === 'float' ? num(c, 'value') : undefined; for (let i = Math.min(500, num(c, 'number-columns-repeated') ?? 1); i > 0; i--) row.push(attr(c, 'value-type') === 'float' ? (v != null && Number.isFinite(v) ? v : null) : kid(c, 'p')?.textContent || null); }
    for (let i = Math.min(500, num(r, 'number-rows-repeated') ?? 1); i > 0 && rows.length < 5000; i--) rows.push(row);
  }
  const col = (k: number) => rows.slice(1).map((r) => r[k] ?? null), nums = (k: number) => col(k).map((v) => (typeof v === 'number' ? v : null));
  const ref = (s: string | null) => { const m = REF.exec(s?.trim().replace(/\$(?=')/g, '') ?? ''); if (!m || !book || m[1] === 'local-table' || !m[1]) return undefined; const d = (a: string) => a.replace(/\$/g, '').replace(/^([A-Z]+)(\d+)$/, '$$$1$$$2'); return `${quoteSheet(m[1].replace(/^'|'$/g, '').replace(/''/g, "'"))}!${d(m[2])}${m[3] ? ':' + d(m[3]) : ''}`; };
  const xAxis = kids(plot, 'axis').find((a) => attr(a, 'dimension') === 'x') ?? null, catRef = ref(attr(kid(xAxis, 'categories'), 'cell-range-address')), hue = (e: Element | null) => { const g = kid(style(e), 'graphic-properties'), c = attr(g, 'fill-color') ?? attr(g, 'stroke-color'); return c && /^#[0-9a-f]{6}$/i.test(c) ? c.toLowerCase() : undefined; };
  let shift = 0; // scatter charts put their X columns into the table as well
  let xs: (number | null)[] | undefined, xRef: string | undefined;
  const series = kids(plot, 'series').map((s, i): ChartSeries => {
    const dom = kid(s, 'domain'), addr = attr(s, 'values-cell-range-address'), local = /^\$?local-table\.\$?([A-Z]+)/.exec(addr ?? ''), k = (l: RegExpExecArray | null) => (l ? [...l[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1 : -1);
    if (dom) { const a = attr(dom, 'cell-range-address'), l = k(/^\$?local-table\.\$?([A-Z]+)/.exec(a ?? '')); xs = nums(l >= 0 ? l : 1 + shift); xRef = ref(a); if (l < 0) shift++; }
    const at = local ? k(local) : i + 1 + shift, pts = kids(s, 'data-point').flatMap((p) => Array(Math.min(500, num(p, 'repeated') ?? 1)).fill(hue(p) ?? null));
    const r = ref(addr), nameRef = ref(attr(s, 'label-cell-address')), c = hue(s), line = attr(s, 'class')?.endsWith('line') && type === 'column';
    return { name: String(rows[0]?.[at] ?? ''), values: nums(at), ...(r ? { ref: r } : {}), ...(nameRef ? { nameRef } : {}), ...(type === 'scatter' && xs ? { xs, ...(xRef ? { xRef } : {}) } : {}), ...(c && !isPie(type) ? { color: c } : {}), ...(isPie(type) && pts.some(Boolean) ? { points: pts } : {}), ...(line ? { line: true } : {}) };
  });
  if (!series.length) return null;
  const fs = Math.round((len(attr(kid(style(xAxis), 'text-properties'), 'font-size')) ?? 0) * 10) / 10;
  return {
    type, title: all(kid(ch, 'title') ?? ch.ownerDocument.createElement('x'), 'p').map((p) => p.textContent).join(' '), cats: type === 'scatter' ? [] : col(0).map((v) => String(v ?? '')), ...(catRef ? { catRef } : {}), series, size: fs || 10,
    ...(canStack(type) && yes('percentage') ? { stacked: 'percent' as const } : canStack(type) && yes('stacked') ? { stacked: 'stack' as const } : {}),
    ...(type === 'bar' && attr(props(xAxis), 'reverse-direction') !== 'true' ? { up: true } : {}),
  };
}
