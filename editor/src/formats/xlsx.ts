import { filteredOut } from '../sheet/rules';
import { nextOf, readExtras, writeExtras } from './xlsx-extras';
import * as XLSX from 'xlsx';
import type { Border, Cell, CellStyle, Row, Scalar, Sheet, SheetChart, SheetData } from '../types';
import { uid } from '../types';
import { a1, Calc, FErr, parseA1, parseRange, shiftFormula } from '../sheet/formula';
import { resolveChart } from '../chart/model';
import { DEF_H, DEF_W } from '../sheet/ops';
import { setOfficeType } from './docx';
import { addChart, chartGraphic, chartRid, readChart, schemeColors, updateChart } from './ooxmlchart';
import { CT, Pkg } from './pkg';
import { all, attr, esc, kid, kids, num, parseXml, round, toXml, XML_HEAD } from './xml';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PALETTE = ('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333').split(' ').map((c) => '#' + c.toLowerCase());
const BUILTIN: Record<number, string> = { 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '"$"#,##0', 6: '"$"#,##0;[Red]-"$"#,##0', 7: '"$"#,##0.00', 8: '"$"#,##0.00;[Red]-"$"#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm', 37: '#,##0;(#,##0)', 38: '#,##0;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@' };

export function tint(hex: string, t: number): string {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn;
  let l = (mx + mn) / 2;
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1));
  const h = d === 0 ? 0 : mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  return hsl(h, s, l);
}
export function hsl(h: number, s: number, l: number): string {
  const c = (1 - Math.abs(2 * l - 1)) * s, x = c * (1 - Math.abs((h % 2) - 1)), m = l - c / 2;
  const [r, g, b] = h < 1 ? [c, x, 0] : h < 2 ? [x, c, 0] : h < 3 ? [0, c, x] : h < 4 ? [0, x, c] : h < 5 ? [x, 0, c] : [c, 0, x];
  return '#' + [r, g, b].map((v) => Math.max(0, Math.min(255, Math.round((v + m) * 255))).toString(16).padStart(2, '0')).join('');
}
function themeColors(d: Document | undefined): string[] {
  const s = d ? all(d, 'clrScheme')[0] : null;
  const g = (n: string) => { const c = kid(s, n)?.firstElementChild; return '#' + (attr(c, 'lastClr') ?? attr(c, 'val') ?? '000000').toLowerCase(); };
  return s ? ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(g) : [];
}

type ColorOf = (e: Element | null) => string | undefined;
function readStyles(d: Document | undefined, theme: string[]): { styles: CellStyle[]; dxfs: CellStyle[]; color: ColorOf } {
  const root = d?.documentElement;
  if (!root) return { styles: [{}], dxfs: [], color: () => undefined };
  const pal = kids(kid(root, 'colors', 'indexedColors'), 'rgbColor').map((c) => '#' + (attr(c, 'rgb') ?? '').slice(-6).toLowerCase());
  const color: ColorOf = (e) => {
    if (!e) return undefined;
    const c = attr(e, 'rgb'), t = num(e, 'theme'), i = num(e, 'indexed');
    const base = c ? '#' + c.slice(-6).toLowerCase() : t != null ? theme[t] : i != null && i < 64 ? (pal[i] ?? PALETTE[i]) : undefined;
    const tn = num(e, 'tint');
    return base && tn ? tint(base, tn) : base;
  };
  const nfs: Record<number, string> = { ...BUILTIN };
  for (const n of kids(kid(root, 'numFmts'))) nfs[num(n, 'numFmtId')!] = attr(n, 'formatCode') ?? '';
  const yes = (e: Element | null) => !!e && !['0', 'false', 'none'].includes(attr(e, 'val') ?? '1');
  const fontOf = (f: Element): CellStyle => ({ b: yes(kid(f, 'b')), i: yes(kid(f, 'i')), u: yes(kid(f, 'u')), s: yes(kid(f, 'strike')), color: color(kid(f, 'color')), font: attr(kid(f, 'name'), 'val') ?? undefined, size: num(kid(f, 'sz'), 'val') });
  const fonts = kids(kid(root, 'fonts')).map(fontOf);
  const fills = kids(kid(root, 'fills')).map((f) => { const p = kid(f, 'patternFill'); if (!p) return color(all(f, 'color')[0]); const t = attr(p, 'patternType'); return t && t !== 'none' ? color(kid(p, 'fgColor')) ?? (t === 'solid' ? undefined : '#d9d9d9') : undefined; });
  const borderOf = (b: Element) => {
    const o: NonNullable<CellStyle['border']> = {};
    for (const [k, n] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']] as const) { const e = kid(b, n), w = attr(e, 'style'); if (w && w !== 'none') o[k] = { w, c: color(kid(e, 'color')) ?? '#000000' }; }
    return Object.keys(o).length ? o : undefined;
  };
  const borders = kids(kid(root, 'borders')).map(borderOf), full = (s: CellStyle) => Object.fromEntries(Object.entries(s).filter(([, q]) => q != null && q !== false)) as CellStyle;
  // Styles of colour rules say only what they change.
  const dxfs = kids(kid(root, 'dxfs'), 'dxf').map((x) => { const f = kid(x, 'font'), p = kid(x, 'fill', 'patternFill'), b = kid(x, 'border'), t = attr(p, 'patternType'); return full({ ...(f ? fontOf(f) : {}), bg: t === 'none' ? undefined : color(kid(p, 'bgColor')) ?? color(kid(p, 'fgColor')), border: b ? borderOf(b) : undefined, nf: attr(kid(x, 'numFmt'), 'formatCode') ?? undefined }); });
  const base = fonts[0] ?? {};
  const styles = kids(kid(root, 'cellXfs'), 'xf').map((x, i) => {
    const f = fonts[num(x, 'fontId') ?? 0] ?? {}, al = kid(x, 'alignment'), h = attr(al, 'horizontal'), v = attr(al, 'vertical');
    const s: CellStyle = {
      xf: i, b: f.b, i: f.i, u: f.u, s: f.s, color: f.color === '#000000' ? undefined : f.color, font: f.font === base.font && i === 0 ? undefined : f.font, size: f.size,
      bg: fills[num(x, 'fillId') ?? 0], border: borders[num(x, 'borderId') ?? 0], nf: nfs[num(x, 'numFmtId') ?? 0],
      align: h === 'left' || h === 'center' || h === 'right' ? h : h === 'centerContinuous' ? 'center' : undefined, valign: v === 'top' ? 'top' : v === 'center' ? 'middle' : undefined, wrap: attr(al, 'wrapText') === '1' || attr(al, 'wrapText') === 'true',
    };
    return full(s);
  });
  return { styles, dxfs, color };
}
const PX = 7; // width of "0" in Calibri 11

export async function readXlsx(bytes: Uint8Array): Promise<{ data: SheetData; lossy: string[] }> {
  const pkg = await Pkg.open(bytes);
  const main = pkg.rel('', 'officeDocument') ?? 'xl/workbook.xml';
  const wb = pkg.xml(main);
  if (!wb) throw new Error('This file is damaged and could not be opened.');
  const { styles, dxfs, color } = readStyles(pkg.xml(pkg.rel(main, 'styles')), themeColors(pkg.xml(pkg.rel(main, 'theme'))));
  const text = (e: Element) => kids(e).map((c) => (c.localName === 't' ? c.textContent : c.localName === 'r' ? kid(c, 't')?.textContent ?? '' : '')).join('').replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
  const strings = kids(pkg.xml(pkg.rel(main, 'sharedStrings'))?.documentElement, 'si').map(text);
  const d1904 = ['1', 'true'].includes(attr(kid(wb.documentElement, 'workbookPr'), 'date1904') ?? '');
  const rels = new Map(pkg.rels(main).map((r) => [r.id, r]));
  const sheets: Sheet[] = [];
  let scheme: Record<string, string> | undefined;
  for (const sh of kids(kid(wb.documentElement, 'sheets'))) {
    const rel = rels.get(sh.getAttributeNS(RNS, 'id') ?? attr(sh, 'id') ?? '');
    if (!rel || rel.type !== 'worksheet') continue;
    const x = pkg.xml(rel.target)?.documentElement;
    if (!x) continue;
    const s: Sheet = { id: uid(), name: attr(sh, 'name') ?? 'Sheet', rows: {}, colW: {}, rowH: {}, merges: [], part: rel.target, ...(attr(sh, 'state') && attr(sh, 'state') !== 'visible' ? { hidden: true } : {}) };
    for (const c of kids(kid(x, 'cols'))) {
      const w = ['1', 'true'].includes(attr(c, 'hidden') ?? '') ? 0 : Math.round((num(c, 'width') ?? 9) * PX + 5);
      const a = (num(c, 'min') ?? 1) - 1, z = Math.min((num(c, 'max') ?? 1) - 1, a + 1000);
      for (let i = a; i <= z; i++) s.colW[i] = w;
    }
    const shared = new Map<string, { f: string; r: number; c: number }>();
    let ri = -1;
    for (const r of kids(kid(x, 'sheetData'), 'row')) {
      ri = (num(r, 'r') ?? ri + 2) - 1;
      const ht = num(r, 'ht');
      if (['1', 'true'].includes(attr(r, 'hidden') ?? '')) s.rowH[ri] = 0; else if (ht != null) s.rowH[ri] = Math.round(ht / 0.75);
      const row: Row = {};
      let ci = -1;
      for (const c of kids(r, 'c')) {
        const at = parseA1(attr(c, 'r') ?? '');
        ci = at ? at.c : ci + 1;
        const cell: Cell = {}, t = attr(c, 't') ?? 'n', v = kid(c, 'v')?.textContent, fe = kid(c, 'f');
        const si = num(c, 's');
        if (si) cell.s = si;
        if (t === 's' && v != null) { cell.v = strings[+v] ?? ''; cell.ss = +v; }
        else if (t === 'inlineStr') cell.v = kid(c, 'is') ? text(kid(c, 'is')!) : '';
        else if (v != null) cell.v = t === 'b' ? v === '1' || v === 'true' : t === 'str' || t === 'e' ? v : t === 'd' ? (Date.parse(v.endsWith('Z') ? v : v + 'Z') - Date.UTC(1899, 11, 30)) / 864e5 : parseFloat(v);
        // Mac-era workbooks count from 1904; convert dates so everything uses one calendar.
        if (d1904 && typeof cell.v === 'number' && t === 'n' && cell.v >= 1 && XLSX.SSF.is_date(styles[si ?? 0]?.nf ?? '')) cell.v += 1462;
        if (fe) {
          const kind = attr(fe, 't'), body = fe.textContent ?? '';
          if (kind === 'shared') {
            const id = attr(fe, 'si') ?? '';
            if (body) { shared.set(id, { f: body, r: ri, c: ci }); cell.f = body; } else { const m = shared.get(id); if (m) cell.f = shiftFormula(m.f, ri - m.r, ci - m.c); }
          } else if (kind !== 'dataTable' && body) { cell.f = body; if (kind === 'array') cell.arr = attr(fe, 'ref') ?? undefined; }
        }
        if (cell.v != null || cell.f != null || cell.s) row[ci] = cell;
      }
      if (Object.keys(row).length) s.rows[ri] = row;
    }
    for (const m of kids(kid(x, 'mergeCells'))) { const g = parseRange(attr(m, 'ref') ?? ''); if (g) s.merges.push(g); }
    readExtras(pkg, rel.target, x, s, color, dxfs, text);
    const dp = pkg.rel(rel.target, 'drawing'), dr = pkg.xml(dp)?.documentElement;
    if (dp && dr) {
      const charts = anchors(pkg, dp, dr, s).map(({ part, box }): SheetChart => { scheme ??= schemeColors(pkg.xml(pkg.rel(main, 'theme'))); let chart = null; try { chart = readChart(pkg.xml(part), scheme); } catch { /* keep it, undrawn */ } return { id: uid(), ...box, chart, part, was: JSON.stringify([box, chart]) }; });
      if (charts.length) s.charts = charts;
    }
    sheets.push(s);
  }
  if (!sheets.length) throw new Error('This workbook has no worksheets in it.');
  const names: Record<string, string> = {};
  for (const n of kids(kid(wb.documentElement, 'definedNames'))) if (attr(n, 'localSheetId') == null && !(attr(n, 'name') ?? '').startsWith('_xlnm')) names[attr(n, 'name')!] = n.textContent ?? '';
  return { data: { kind: 'sheet', sheets, styles: styles.length ? styles : [{}], names }, lossy: [] };
}

function blankXlsx(): Pkg {
  const t = CT + 'spreadsheetml.';
  const p = Pkg.blank('xl/workbook.xml', t + 'sheet.main+xml', { 'xl/styles.xml': t + 'styles+xml' });
  p.addRel('xl/workbook.xml', 'styles', 'xl/styles.xml');
  p.set('xl/workbook.xml', `${XML_HEAD}<workbook xmlns="${NS}" xmlns:r="${RNS}"><bookViews><workbookView/></bookViews><sheets/></workbook>`);
  p.set('xl/styles.xml', `${XML_HEAD}<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  return p;
}

/* ---------- charts on sheets ---------- */

const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
type Box = { x: number; y: number; w: number; h: number };
const sum = (n: number, sizes: Record<number, number>, def: number) => { let p = n * def; for (const k in sizes) if (+k < n) p += sizes[k] - def; return p; };
/** Find the row or column under a pixel, and how far into it. */
const under = (px: number, sizes: Record<number, number>, def: number) => { let i = 0, p = Math.max(0, px); while (i < 1048575) { const z = sizes[i] ?? def; if (p < z) break; p -= z; i++; } return { i, off: Math.round(p * 9525) }; };
/** The anchors of a drawing that hold charts. */
function anchors(pkg: Pkg, dp: string, root: Element, s: Sheet) {
  const rels = new Map(pkg.rels(dp).map((r) => [r.id, r.target]));
  return kids(root).flatMap((e) => {
    const frame = kid(e, 'graphicFrame'), rid = frame && chartRid(frame), part = rid && rels.get(rid);
    if (!part) return [];
    const at = (p: Element | null) => { const n = (k: string) => +(kid(p, k)?.textContent ?? 0) || 0; return { x: sum(n('col'), s.colW, DEF_W) + n('colOff') / 9525, y: sum(n('row'), s.rowH, DEF_H) + n('rowOff') / 9525 }; };
    const from = kid(e, 'from') ? at(kid(e, 'from')) : { x: (num(kid(e, 'pos'), 'x') ?? 0) / 9525, y: (num(kid(e, 'pos'), 'y') ?? 0) / 9525 }, to = kid(e, 'to') ? at(kid(e, 'to')) : null, ext = kid(e, 'ext');
    const box: Box = { x: Math.round(from.x), y: Math.round(from.y), w: Math.round(to ? to.x - from.x : (num(ext, 'cx') ?? 0) / 9525), h: Math.round(to ? to.y - from.y : (num(ext, 'cy') ?? 0) / 9525) };
    return [{ e, part, rid: rid!, box }];
  });
}
/** Bring the sheet's drawing in line with its charts. Returns the drawing part if the sheet now needs one it didn't have. */
function writeCharts(pkg: Pkg, sheetPart: string, s: Sheet, b: SheetData, calc: Calc): string | null {
  const had = pkg.rel(sheetPart, 'drawing');
  if (!s.charts || (!had && !s.charts.some((c) => c.chart))) return null;
  const dp = had ?? pkg.free('xl/drawings/drawing', '.xml');
  const d = (had && pkg.xml(had)) || parseXml(`<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>`), root = d.documentElement;
  const old = had ? anchors(pkg, had, root, s) : [], kept = new Set<string>();
  const bring = (xml: string) => d.importNode(parseXml(`<x xmlns:xdr="${XDR}">${xml}</x>`).documentElement.firstElementChild!, true);
  const corner = (tag: string, x: number, y: number) => { const c = under(x, s.colW, DEF_W), r = under(y, s.rowH, DEF_H); return `<xdr:${tag}><xdr:col>${c.i}</xdr:col><xdr:colOff>${c.off}</xdr:colOff><xdr:row>${r.i}</xdr:row><xdr:rowOff>${r.off}</xdr:rowOff></xdr:${tag}>`; };
  if (!had) pkg.set(dp, d); // so relationships have something to belong to
  let id = Math.max(1, ...all(d, 'cNvPr').map((e) => num(e, 'id') ?? 0)) + 1;
  for (const c of s.charts) {
    const o = c.part && !kept.has(c.part) ? old.find((a) => a.part === c.part) : undefined;
    const now = c.chart && resolveChart(c.chart, b, calc);
    if (o) {
      kept.add(o.part);
      const [box, chart] = c.was ? JSON.parse(c.was) : [o.box, null];
      if (JSON.stringify(box) !== JSON.stringify({ x: c.x, y: c.y, w: c.w, h: c.h }) || JSON.stringify(o.box) !== JSON.stringify(box)) {
        const swap = (tag: string, xml: string) => { const q = kid(o.e, tag); if (q) o.e.replaceChild(bring(xml), q); };
        swap('from', corner('from', c.x, c.y)); swap('to', corner('to', c.x + c.w, c.y + c.h));
        swap('pos', `<xdr:pos x="${c.x * 9525}" y="${c.y * 9525}"/>`); swap('ext', `<xdr:ext cx="${c.w * 9525}" cy="${c.h * 9525}"/>`);
      }
      if (now && JSON.stringify(chart) !== JSON.stringify(c.chart)) updateChart(pkg, o.part, chart, now);
    } else if (now) {
      const part = addChart(pkg, 'xl', now), rid = pkg.addRel(dp, 'chart', part);
      root.appendChild(bring(`<xdr:twoCellAnchor>${corner('from', c.x, c.y)}${corner('to', c.x + c.w, c.y + c.h)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id++}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" x="0" y="0"/><a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" cx="0" cy="0"/></xdr:xfrm>${chartGraphic(rid)}</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`));
    }
  }
  for (const o of old) if (!kept.has(o.part)) { o.e.remove(); pkg.removeRel(dp, o.rid); pkg.delete(o.part); }
  pkg.set(dp, d);
  if (had) return null;
  pkg.addType(dp, CT + 'drawing+xml');
  return dp;
}

export async function writeXlsx(b: SheetData, origin?: Uint8Array, ext = 'xlsx'): Promise<Uint8Array> {
  const pkg = origin ? await Pkg.open(origin) : blankXlsx();
  const main = pkg.rel('', 'officeDocument') ?? 'xl/workbook.xml';
  const wb = pkg.xml(main)!, root = wb.documentElement;
  const sp = pkg.rel(main, 'styles') ?? 'xl/styles.xml', sd = pkg.xml(sp) ?? parseXml(blankXlsx().text('xl/styles.xml')!);
  const orig = origin ? readStyles(sd, themeColors(pkg.xml(pkg.rel(main, 'theme')))).styles : [];

  // Append styles that aren't in the file yet; existing ones keep their index.
  const add = (list: string, xml: string) => {
    const l = kid(sd.documentElement, list)!;
    l.appendChild(sd.importNode(parseXml(xml.replace(/^<(\w+)/, `<$1 xmlns="${sd.documentElement.namespaceURI}"`)).documentElement, true));
    const n = kids(l).length;
    l.setAttribute('count', String(n));
    return n - 1;
  };
  const fmtIds = new Map<string, number>(Object.entries(BUILTIN).filter(([i]) => ![5, 6, 7, 8, 14, 22, 37, 38, 39, 40, 44].includes(+i)).map(([i, f]) => [f, +i]));
  fmtIds.set('m/d/yyyy', 14);
  for (const n of kids(kid(sd.documentElement, 'numFmts'))) fmtIds.set(attr(n, 'formatCode') ?? '', num(n, 'numFmtId')!);
  const fmtId = (f?: string) => {
    if (!f || f === 'General') return 0;
    if (!fmtIds.has(f)) {
      let l = kid(sd.documentElement, 'numFmts');
      if (!l) { l = sd.createElementNS(sd.documentElement.namespaceURI, 'numFmts'); sd.documentElement.insertBefore(l, sd.documentElement.firstChild); }
      const id = Math.max(163, ...fmtIds.values()) + 1;
      add('numFmts', `<numFmt numFmtId="${id}" formatCode="${esc(f)}"/>`);
      fmtIds.set(f, id);
    }
    return fmtIds.get(f)!;
  };
  const same = (x: CellStyle, y: CellStyle) => { const k = (s: CellStyle) => JSON.stringify(Object.entries(s).filter(([n]) => n !== 'xf').sort()); return k(x) === k(y); };
  const xfMemo: (number | undefined)[] = [];
  const usedStyles = new Set<number>([0]);
  for (const s of b.sheets) for (const r in s.rows) for (const c in s.rows[r]) usedStyles.add(s.rows[r][c].s ?? 0);
  const memoPart = new Map<string, number>();
  const part = (list: string, xml: string) => { const k = list + xml; if (!memoPart.has(k)) memoPart.set(k, add(list, xml)); return memoPart.get(k)!; };
  const firstFont = kid(sd.documentElement, 'fonts', 'font');
  for (const i of usedStyles) {
    const s = b.styles[i] ?? {}, o = s.xf != null ? orig[s.xf] : undefined;
    if (o && same(s, o)) { xfMemo[i] = s.xf; continue; }
    if (!origin && i === 0 && !Object.keys(s).length) { xfMemo[i] = 0; continue; }
    const c = (x: string) => `rgb="FF${x.slice(1).toUpperCase()}"`;
    const oldXf = o ? kids(kid(sd.documentElement, 'cellXfs'), 'xf')[s.xf!] : null;
    const eq = (...k: (keyof CellStyle)[]) => o && k.every((n) => JSON.stringify(o[n]) === JSON.stringify(s[n]));
    const font = eq('b', 'i', 'u', 's', 'color', 'font', 'size') ? num(oldXf, 'fontId') ?? 0 : part('fonts', `<font>${s.b ? '<b/>' : ''}${s.i ? '<i/>' : ''}${s.s ? '<strike/>' : ''}${s.u ? '<u/>' : ''}<sz val="${s.size ?? num(kid(firstFont, 'sz'), 'val') ?? 11}"/>${s.color ? `<color ${c(s.color)}/>` : '<color theme="1"/>'}<name val="${esc(s.font ?? attr(kid(firstFont, 'name'), 'val') ?? 'Calibri')}"/><family val="2"/></font>`.replace(origin ? '\0' : '<color theme="1"/>', ''));
    const fill = eq('bg') ? num(oldXf, 'fillId') ?? 0 : s.bg ? part('fills', `<fill><patternFill patternType="solid"><fgColor ${c(s.bg)}/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const side = (n: string, e?: Border) => (e ? `<${n} style="${esc(e.w)}"><color ${c(e.c)}/></${n}>` : `<${n}/>`);
    const bd = eq('border') ? num(oldXf, 'borderId') ?? 0 : s.border ? part('borders', `<border>${side('left', s.border.l)}${side('right', s.border.r)}${side('top', s.border.t)}${side('bottom', s.border.b)}<diagonal/></border>`) : 0;
    const nf = eq('nf') ? num(oldXf, 'numFmtId') ?? 0 : fmtId(s.nf);
    const al = [s.align && `horizontal="${s.align}"`, s.valign && s.valign !== 'bottom' && `vertical="${s.valign === 'middle' ? 'center' : s.valign}"`, s.wrap && 'wrapText="1"'].filter(Boolean).join(' ');
    const prot = kid(oldXf, 'protection');
    xfMemo[i] = part('cellXfs', `<xf numFmtId="${nf}" fontId="${font}" fillId="${fill}" borderId="${bd}" xfId="${attr(oldXf, 'xfId') ?? 0}" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${al ? `<alignment ${al}/>` : ''}${prot ? toXml(prot) : ''}</xf>`);
  }
  const dxf = (s: CellStyle): number => {
    let l = kid(sd.documentElement, 'dxfs');
    if (!l) { l = sd.createElementNS(sd.documentElement.namespaceURI, 'dxfs'); sd.documentElement.insertBefore(l, kids(sd.documentElement).find((k) => ['tableStyles', 'colors', 'extLst'].includes(k.localName)) ?? null); }
    const c = (x: string) => `rgb="FF${x.slice(1).toUpperCase()}"`, side = (n: string, e?: Border) => (e ? `<${n} style="${esc(e.w)}"><color ${c(e.c)}/></${n}>` : ''), font = `${s.b ? '<b/>' : ''}${s.i ? '<i/>' : ''}${s.s ? '<strike/>' : ''}${s.u ? '<u/>' : ''}${s.color ? `<color ${c(s.color)}/>` : ''}`;
    return part('dxfs', `<dxf>${font ? `<font>${font}</font>` : ''}${s.nf ? `<numFmt numFmtId="${fmtId(s.nf)}" formatCode="${esc(s.nf)}"/>` : ''}${s.bg ? `<fill><patternFill patternType="solid"><fgColor ${c(s.bg)}/><bgColor ${c(s.bg)}/></patternFill></fill>` : ''}${s.border ? `<border>${side('left', s.border.l)}${side('right', s.border.r)}${side('top', s.border.t)}${side('bottom', s.border.b)}</border>` : ''}</dxf>`);
  };

  const calc = new Calc(b);
  const sheetData = (si: number): string => {
    const s = b.sheets[si], out = filteredOut(b, calc, si), idx = new Set([...Object.keys(s.rows), ...Object.keys(s.rowH), ...out].map(Number));
    return `<sheetData>${[...idx].sort((x, y) => x - y).map((r) => {
      const row = s.rows[r] ?? {}, h = s.rowH[r];
      const cells = Object.keys(row).map(Number).sort((x, y) => x - y).map((c) => {
        const x = row[c], st = xfMemo[x.s ?? 0], head = `<c r="${a1(r, c)}"${st ? ` s="${st}"` : ''}`;
        const v = x.f != null ? calc.get(si, r, c) : x.v;
        const f = x.f != null ? (x.arr ? `<f t="array" ref="${esc(x.arr)}">${esc(x.f)}</f>` : `<f>${esc(x.f)}</f>`) : '';
        if (v == null) return f || st ? `${head}>${f}</c>` : '';
        if (v instanceof FErr) return `${head} t="e">${f}<v>${esc(v.code === '#CYCLE!' ? '#REF!' : v.code)}</v></c>`;
        if (typeof v === 'number') return `${head}>${f}<v>${v}</v></c>`;
        if (typeof v === 'boolean') return `${head} t="b">${f}<v>${+v}</v></c>`;
        if (f) return `${head} t="str">${f}<v>${esc(v)}</v></c>`;
        if (/^#(REF!|N\/A|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!)$/.test(v)) return `${head} t="e"><v>${esc(v)}</v></c>`;
        if (origin && x.ss != null) return `${head} t="s"><v>${x.ss}</v></c>`;
        return `${head} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
      }).join('');
      return `<row r="${r + 1}"${h ? ` ht="${round(h * 0.75)}" customHeight="1"` : ''}${h === 0 || out.has(r) ? ' hidden="1"' : ''}>${cells}</row>`;
    }).join('')}</sheetData>`;
  };
  const cols = (s: Sheet) => { const k = Object.keys(s.colW).map(Number).sort((x, y) => x - y); return k.length ? `<cols>${k.map((c) => `<col min="${c + 1}" max="${c + 1}" width="${round(Math.max(0, s.colW[c] - 5) / PX, 4)}"${s.colW[c] === 0 ? ' hidden="1"' : ''} customWidth="1"/>`).join('')}</cols>` : ''; };
  const merges = (s: Sheet) => (s.merges.length ? `<mergeCells count="${s.merges.length}">${s.merges.map((m) => `<mergeCell ref="${a1(m.r1, m.c1)}:${a1(m.r2, m.c2)}"/>`).join('')}</mergeCells>` : '');

  const list = kid(root, 'sheets')!, old = kids(list), rels = new Map(pkg.rels(main).map((r) => [r.id, r.target]));
  const byPart = new Map(old.map((e) => [rels.get(e.getAttributeNS(RNS, 'id') ?? '') ?? '', e]));
  let nextId = Math.max(0, ...old.map((e) => num(e, 'sheetId') ?? 0)) + 1;
  const order: Element[] = [], keep = new Set<string>();
  b.sheets.forEach((s, i) => {
    let el = s.part ? byPart.get(s.part) : undefined;
    let path = s.part!;
    if (!el || keep.has(path)) {
      path = pkg.free('xl/worksheets/sheet', '.xml');
      pkg.set(path, `${XML_HEAD}<worksheet xmlns="${NS}" xmlns:r="${RNS}"><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>`);
      pkg.addType(path, CT + 'spreadsheetml.worksheet+xml');
      el = wb.createElementNS(root.namespaceURI, 'sheet');
      el.setAttribute('sheetId', String(nextId++));
      el.setAttributeNS(RNS, 'r:id', pkg.addRel(main, 'worksheet', path));
    } else keep.add(path);
    {
      const d = pkg.xml(path)!, x = d.documentElement;
      writeExtras(pkg, path, x, path === s.part ? s : { ...s, part: undefined }, dxf);
      // Swap the parts we edit and leave everything else (charts, rules, print setup) in place.
      const put = (name: string, xml: string) => {
        const e = kid(x, name);
        const mark = d.createTextNode(`@@${name}@@`);
        if (e) x.replaceChild(mark, e); else x.insertBefore(mark, nextOf(x, name));
        return [`@@${name}@@`, xml] as const;
      };
      const reps = [put('cols', cols(s)), put('sheetData', sheetData(i)), put('mergeCells', merges(s))];
      kid(x, 'dimension')?.remove();
      const dp = writeCharts(pkg, path, s, b, calc);
      if (dp) { const e = d.createElementNS(x.namespaceURI, 'drawing'); e.setAttributeNS(RNS, 'r:id', pkg.addRel(path, 'drawing', dp)); x.insertBefore(e, nextOf(x, 'drawing')); }
      let out = toXml(x);
      for (const [m, v] of reps) out = out.replace(m, () => v);
      pkg.set(path, XML_HEAD + out);
    }
    el.setAttribute('name', s.name);
    if (s.hidden) el.getAttribute('state') || el.setAttribute('state', 'hidden'); else el.removeAttribute('state');
    order.push(el);
  });
  pkg.set(sp, sd);
  const gone = old.filter((e) => !order.includes(e) && [...byPart].some(([p, x]) => x === e && pkg.rels(main).find((r) => r.target === p)?.type === 'worksheet'));
  // Chart sheets and other sheet kinds we don't show stay where they were, at the end.
  const others = old.filter((e) => !order.includes(e) && !gone.includes(e));
  for (const e of gone) { const id = e.getAttributeNS(RNS, 'id')!; pkg.delete(rels.get(id)!); pkg.removeRel(main, id); }
  const final = [...order, ...others];
  let dn = kid(root, 'definedNames');
  for (const n of kids(dn)) { const l = num(n, 'localSheetId'); const nm = attr(n, 'name') ?? ''; if (l == null) { const v = b.names?.[nm]; if (v != null) n.textContent = v; else if (!nm.startsWith('_xlnm')) n.remove(); continue; } const sh = b.sheets.find((s) => s.part && byPart.get(s.part) === old[l]); if (nm === '_xlnm._FilterDatabase' && sh?.was && sh.was.filter !== JSON.stringify(sh.filter ?? null)) { n.remove(); continue; } const k = final.indexOf(old[l]); if (k < 0) n.remove(); else n.setAttribute('localSheetId', String(k)); }
  const known = new Set(kids(dn).filter((n) => attr(n, 'localSheetId') == null).map((n) => attr(n, 'name')));
  for (const [k, v] of Object.entries(b.names ?? {})) if (!known.has(k)) {
    if (!dn) { dn = wb.createElementNS(root.namespaceURI, 'definedNames'); root.insertBefore(dn, kids(root).find((q) => ['calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'].includes(q.localName)) ?? null); }
    const n = wb.createElementNS(root.namespaceURI, 'definedName');
    n.setAttribute('name', k); n.textContent = v; dn.appendChild(n);
  }
  if (dn && !kids(dn).length) dn.remove();
  while (list.firstChild) list.removeChild(list.firstChild);
  for (const e of final) list.appendChild(e);
  const view = kid(root, 'bookViews', 'workbookView');
  if (view && gone.length) for (const a of ['activeTab', 'firstSheet']) view.removeAttribute(a);
  kid(root, 'workbookPr')?.removeAttribute('date1904');
  // Have Excel recalculate on load, and drop the now-stale calculation order.
  let cp = kid(root, 'calcPr');
  if (!cp) { cp = wb.createElementNS(root.namespaceURI, 'calcPr'); root.insertBefore(cp, kids(root).find((k) => ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'].includes(k.localName)) ?? null); }
  cp.setAttribute('fullCalcOnLoad', '1');
  const cc = pkg.rels(main).find((r) => r.type === 'calcChain');
  if (cc) { pkg.removeRel(main, cc.id); pkg.delete(cc.target); }
  pkg.set(main, wb);
  setOfficeType(pkg, main, 'excel', ext);
  return pkg.save();
}

/* ---------- everything else goes through SheetJS ---------- */

const NOTE = (c: XLSX.CellObject) => (c.c as { t?: string }[] | undefined)?.map((x) => x.t ?? '').join('\n').trim();
export function readOther(bytes: Uint8Array, ext: string): { data: SheetData; lossy: string[] } {
  let wb: XLSX.WorkBook;
  const textual = ['csv', 'tsv', 'tab', 'txt'].includes(ext);
  try {
    // Keep "007" and "1-2" as typed: our own parser decides what is a number.
    wb = textual ? XLSX.read(decodeText(bytes), { type: 'string', raw: true, ...(ext === 'tsv' || ext === 'tab' ? { FS: '\t' } : {}) }) : XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, cellDates: false, cellStyles: true });
  } catch (e) {
    throw new Error(/password|encrypt/i.test(String(e)) ? 'This file is password-protected. Remove the password in the program that made it, then open it here.' : 'This file is damaged or not a spreadsheet.');
  }
  const styles: CellStyle[] = [{}], byNf = new Map<string, number>();
  const sheets = wb.SheetNames.flatMap((name, i): Sheet[] => {
    const ws = wb.Sheets[name];
    const s: Sheet = { id: uid(), name, rows: {}, colW: {}, rowH: {}, merges: (ws['!merges'] ?? []).map((m) => ({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c })), ...(wb.Workbook?.Sheets?.[i]?.Hidden ? { hidden: true } : {}) };
    (ws['!cols'] ?? []).forEach((c, k) => { if (c) s.colW[k] = c.hidden ? 0 : Math.round(c.wpx ?? 72); });
    (ws['!rows'] ?? []).forEach((c, k) => { if (c && (c.hidden || c.hpx)) s.rowH[k] = c.hidden ? 0 : Math.round(c.hpx ?? 20); });
    const fl = ws['!autofilter'] && parseRange(ws['!autofilter'].ref);
    if (fl) s.filter = { ...fl, cols: {} };
    for (const k in ws) {
      const at = k[0] === '!' ? null : parseA1(k);
      if (!at) continue;
      const x = ws[k] as XLSX.CellObject, cell: Cell = {};
      let nf = typeof x.z === 'string' && x.z !== 'General' ? x.z : undefined;
      if (x.t === 'e') cell.v = x.w ?? '#VALUE!';
      else if (x.v != null && x.t !== 'z') cell.v = x.v as Scalar;
      if (textual && typeof cell.v === 'string') cell.v = csvValue(cell.v);
      if (x.f) cell.f = x.f;
      if (nf) { nf = nf.replace(/\\ /g, ' '); if (!byNf.has(nf)) byNf.set(nf, styles.push({ nf }) - 1); cell.s = byNf.get(nf); }
      if (NOTE(x)) cell.n = NOTE(x);
      if (cell.v != null || cell.f != null || cell.n) (s.rows[at.r] ??= {})[at.c] = cell;
    }
    return [s];
  });
  const names = Object.fromEntries((wb.Workbook?.Names ?? []).filter((n) => n.Sheet == null && n.Ref && !/^_xlnm|^_/.test(n.Name)).map((n) => [n.Name, n.Ref.replace(/^=/, '')]));
  return { data: { kind: 'sheet', ...(Object.keys(names).length ? { names } : {}), sheets: sheets.length ? sheets : [{ id: uid(), name: 'Sheet1', rows: {}, colW: {}, rowH: {}, merges: [] }], styles }, lossy: textual ? [] : ['colours, fonts, borders and charts'] };
}
/** Plain numbers become numbers; IDs with leading zeros and very long digit strings stay text. */
const csvValue = (v: string): Scalar => (/^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(v.trim()) ? +v : v);
export function decodeText(b: Uint8Array): string {
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b);
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(b); } catch { return new TextDecoder('windows-1252').decode(b); }
}

export function writeOther(b: SheetData, ext: string, sheet = 0): Uint8Array {
  const calc = new Calc(b), wb = XLSX.utils.book_new();
  const textual = ext === 'csv' || ext === 'tsv';
  b.sheets.forEach((s, si) => {
    if (textual && si !== sheet) return;
    const ws: XLSX.WorkSheet = {};
    let mr = 0, mc = 0;
    for (const r in s.rows) for (const c in s.rows[r]) {
      const x = s.rows[r][c], v = x.f != null ? calc.get(si, +r, +c) : x.v, z = b.styles[x.s ?? 0]?.nf;
      if (v == null && x.f == null) continue;
      const o: any = v instanceof FErr ? { t: 'e', v: ({ '#NULL!': 0, '#DIV/0!': 7, '#VALUE!': 15, '#REF!': 23, '#NAME?': 29, '#NUM!': 36, '#N/A': 42 } as Record<string, number>)[v.code] ?? 15, w: v.code } : { t: typeof v === 'number' ? 'n' : typeof v === 'boolean' ? 'b' : 's', v };
      if (x.f != null && !textual) o.f = x.f;
      if (z) o.z = z;
      if (x.n && !textual) o.c = [{ a: '', t: x.n }];
      ws[a1(+r, +c)] = o;
      mr = Math.max(mr, +r); mc = Math.max(mc, +c);
    }
    ws['!ref'] = `A1:${a1(mr, mc)}`;
    if (s.merges.length) ws['!merges'] = s.merges.map((m) => ({ s: { r: m.r1, c: m.c1 }, e: { r: m.r2, c: m.c2 } }));
    if (s.filter) ws['!autofilter'] = { ref: `${a1(s.filter.r1, s.filter.c1)}:${a1(s.filter.r2, s.filter.c2)}` };
    const n = Math.max(-1, ...Object.keys(s.colW).map(Number));
    if (n >= 0) ws['!cols'] = Array.from({ length: n + 1 }, (_, i) => (s.colW[i] != null ? { wpx: s.colW[i], hidden: s.colW[i] === 0 } : { wpx: 72 }));
    XLSX.utils.book_append_sheet(wb, ws, s.name.slice(0, 31));
  });
  if (!textual && b.names) wb.Workbook = { ...wb.Workbook, Names: Object.entries(b.names).map(([Name, Ref]) => ({ Name, Ref })) };
  if (textual) return new TextEncoder().encode('\ufeff' + XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]], { FS: ext === 'tsv' ? '\t' : ',' }));
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: (ext === 'xlt' || ext === 'xla' ? 'xls' : ext) as XLSX.BookType, compression: true }));
}
