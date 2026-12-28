import { SLIDE_DEFAULTS, uid, type Node, type ShapeKind, type Slide, type Chart, type SlideEl, type SlidesData, type Transition } from '../types';
import { setOfficeType } from './docx';
import { addChart, chartBook, cloneCharts, chartGraphic, chartRid, dropCharts, readChart } from './ooxmlchart';
import { CT, Pkg, relPath } from './pkg';
import { baseFor, flattenLists, hex, joinText, marksOf, nestLists, paraAttrs, paraOf, runOf, safeHref, type ListInfo, type Para, type Run } from './rich';
import { hsl, tint } from './xlsx';
import { all, attr, dataUrl, esc, kid, kids, num, parseDataUrl, parseXml, round, toXml, XML_HEAD } from './xml';

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const EMU = 9525;
const D = SLIDE_DEFAULTS;

interface Ctx { part: string; theme: Record<string, string>; fonts: { major: string; minor: string }; map: Record<string, string>; themeEl?: Element | null }

function color(parent: Element | null | undefined, cx: Ctx, ph?: string): string | undefined {
  for (const c of kids(parent)) {
    let v: string | undefined;
    if (c.localName === 'srgbClr') v = '#' + (attr(c, 'val') ?? '000000').toLowerCase();
    else if (c.localName === 'sysClr') v = '#' + (attr(c, 'lastClr') ?? '000000').toLowerCase();
    else if (c.localName === 'schemeClr') { const n = attr(c, 'val') ?? ''; v = n === 'phClr' ? ph : cx.theme[cx.map[n] ?? n]; }
    else if (c.localName === 'prstClr') v = ({ black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080' } as Record<string, string>)[attr(c, 'val') ?? ''] ?? '#000000';
    else if (c.localName === 'hslClr') v = hsl((num(c, 'hue') ?? 0) / 3600000, (num(c, 'sat') ?? 0) / 100000, (num(c, 'lum') ?? 0) / 100000);
    else if (c.localName === 'scrgbClr') v = '#' + ['r', 'g', 'b'].map((k) => Math.round(255 * Math.pow((num(c, k) ?? 0) / 100000, 1 / 2.2)).toString(16).padStart(2, '0')).join('');
    if (!v) continue;
    let mul = 1, off = 0, alpha = 1;
    for (const m of kids(c)) {
      const x = (num(m, 'val') ?? 0) / 100000;
      if (m.localName === 'lumMod') mul = x; else if (m.localName === 'lumOff') off = x;
      else if (m.localName === 'shade') v = mix(v, '#000000', 1 - x); else if (m.localName === 'tint') v = mix(v, '#ffffff', 1 - x);
      else if (m.localName === 'alpha') alpha = x;
    }
    if (mul !== 1 || off) v = lum(v, mul, off);
    return alpha < 1 ? v + Math.round(alpha * 255).toString(16).padStart(2, '0') : v;
  }
  return undefined;
}
const mix = (a: string, b: string, t: number) => '#' + [1, 3, 5].map((i) => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, '0')).join('');
const lum = (c: string, mul: number, off: number) => (off ? lumHsl(c, mul, off) : tint(c, mul - 1));
function lumHsl(c: string, mul: number, off: number): string {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16) / 255), mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn, l = (mx + mn) / 2;
  const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0, h = !d ? 0 : mx === r ? ((g - b) / d + 6) % 6 : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return hsl(h, s, Math.min(1, l * mul + off));
}
function fillOf(pr: Element | null | undefined, cx: Ctx, pkg: Pkg, ph?: string): string | null | undefined {
  for (const c of kids(pr)) {
    if (c.localName === 'noFill') return null;
    if (c.localName === 'solidFill') return color(c, cx, ph) ?? null;
    if (c.localName === 'gradFill') {
      const gs = kids(kid(c, 'gsLst'), 'gs').map((g) => [color(g, cx, ph) ?? '#ffffff', (num(g, 'pos') ?? 0) / 1000] as const).sort((x, y) => x[1] - y[1]);
      if (!gs.length) return null;
      const ang = num(kid(c, 'lin'), 'ang');
      return ang != null || !kid(c, 'path') ? `linear-gradient(${Math.round((ang ?? 0) / 60000 + 90)}deg, ${gs.map((g) => `${g[0]} ${g[1]}%`).join(', ')})` : `radial-gradient(circle, ${gs.map((g) => `${g[0]} ${g[1]}%`).join(', ')})`;
    }
    if (c.localName === 'blipFill') {
      const id = attr(kid(c, 'blip'), 'embed'), r = pkg.rels(cx.part).find((x) => x.id === id), b = r && pkg.bytes(r.target);
      return b ? `url("${dataUrl(r!.target, b)}") center/100% 100%` : null;
    }
    if (c.localName === 'pattFill') return color(kid(c, 'bgClr'), cx, ph) ?? null;
  }
  return undefined;
}
const SHAPES: Record<string, ShapeKind> = { rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', diamond: 'diamond', rightArrow: 'rightArrow', line: 'line', straightConnector1: 'line', round2SameRect: 'roundRect', snipRoundRect: 'roundRect', flowChartProcess: 'rect', flowChartAlternateProcess: 'roundRect', flowChartDecision: 'diamond', flowChartConnector: 'ellipse', flowChartTerminator: 'roundRect' };
/** Common preset shapes we don't offer in the toolbar but can still draw. */
const PATHS: Record<string, string> = {
  leftArrow: 'M100 25L50 25L50 0L0 50L50 100L50 75L100 75Z', upArrow: 'M25 100L25 50L0 50L50 0L100 50L75 50L75 100Z', downArrow: 'M25 0L25 50L0 50L50 100L100 50L75 50L75 0Z', leftRightArrow: 'M0 50L25 0L25 25L75 25L75 0L100 50L75 100L75 75L25 75L25 100Z',
  rtTriangle: 'M0 0L100 100L0 100Z', parallelogram: 'M25 0L100 0L75 100L0 100Z', trapezoid: 'M25 0L75 0L100 100L0 100Z', pentagon: 'M50 0L100 38L81 100L19 100L0 38Z', hexagon: 'M25 0L75 0L100 50L75 100L25 100L0 50Z', octagon: 'M29 0L71 0L100 29L100 71L71 100L29 100L0 71L0 29Z',
  star5: 'M50 0L62 38L100 38L69 62L81 100L50 76L19 100L31 62L0 38L38 38Z', homePlate: 'M0 0L75 0L100 50L75 100L0 100Z', chevron: 'M0 0L75 0L100 50L75 100L0 100L25 50Z', plus: 'M33 0L67 0L67 33L100 33L100 67L67 67L67 100L33 100L33 67L0 67L0 33L33 33Z', wedgeRectCallout: 'M0 0L100 0L100 80L45 80L20 100L25 80L0 80Z', wedgeRoundRectCallout: 'M8 0L92 0Q100 0 100 10L100 70Q100 80 92 80L45 80L20 100L25 80L8 80Q0 80 0 70L0 10Q0 0 8 0Z',
  leftBracket: 'M100 0Q0 0 0 10L0 90Q0 100 100 100', rightBracket: 'M0 0Q100 0 100 10L100 90Q100 100 0 100',
};

interface PhInfo { xfrm: Element | null; bodyPr: (Element | null)[]; lst: (Element | null)[]; spPr: (Element | null)[]; kind: string }

const moves = (sld: Element) => kids(sld).filter((e) => e.localName === 'transition' || (e.localName === 'AlternateContent' && all(e, 'transition').length > 0));
function moveOf(sld: Element): Transition | undefined {
  const names = moves(sld).flatMap((e) => (e.localName === 'transition' ? [e] : all(e, 'transition'))).flatMap((e) => kids(e).map((k) => k.localName));
  return (['fade', 'push', 'wipe', 'cover'] as const).find((n) => names.includes(n));
}
const notesBox = (root: Element | null | undefined) => (root ? all(root, 'sp').find((s) => attr(kid(s, 'nvSpPr', 'nvPr', 'ph'), 'type') === 'body') : undefined);
const notesText = (root: Element | null | undefined) => kids(kid(notesBox(root), 'txBody'), 'p').map((p) => kids(p).map((r) => (r.localName === 'br' ? '\n' : kid(r, 't')?.textContent ?? '')).join('')).join('\n').trim();

export async function readPptx(bytes: Uint8Array): Promise<{ data: SlidesData; lossy: string[] }> {
  const pkg = await Pkg.open(bytes);
  const main = pkg.rel('', 'officeDocument') ?? 'ppt/presentation.xml';
  const pres = pkg.xml(main)?.documentElement;
  if (!pres) throw new Error('This file is damaged and could not be opened.');
  const sz = kid(pres, 'sldSz'), w = (num(sz, 'cx') ?? 12192000) / EMU, h = (num(sz, 'cy') ?? 6858000) / EMU;
  const rels = new Map(pkg.rels(main).map((r) => [r.id, r.target]));
  const docs = new Map<string, Element | null>();
  const X = (p: string | undefined) => { if (!p) return null; if (!docs.has(p)) docs.set(p, pkg.xml(p)?.documentElement ?? null); return docs.get(p)!; };
  const themes = new Map<string, Pick<Ctx, 'theme' | 'fonts' | 'themeEl'>>();
  const themeOf = (p: string | undefined) => {
    const key = p ?? '';
    if (!themes.has(key)) {
      const t = X(p), s = t && all(t, 'clrScheme')[0], theme: Record<string, string> = {};
      for (const c of kids(s)) theme[c.localName] = '#' + (attr(c.firstElementChild, 'lastClr') ?? attr(c.firstElementChild, 'val') ?? '000000').toLowerCase();
      const f = t && all(t, 'fontScheme')[0];
      themes.set(key, { theme, themeEl: t, fonts: { major: attr(kid(f, 'majorFont', 'latin'), 'typeface') || 'Calibri', minor: attr(kid(f, 'minorFont', 'latin'), 'typeface') || 'Calibri' } });
    }
    return themes.get(key)!;
  };
  const phOf = (sp: Element) => kid(sp.firstElementChild, 'nvPr', 'ph');
  const findPh = (tree: Element | null, type: string, idx: string | null, byIdx: boolean) => {
    const norm = (t: string) => (t === 'ctrTitle' ? 'title' : t === 'subTitle' || t === 'obj' ? 'body' : t);
    const list = all(tree ?? parseXml('<x/>'), 'sp').filter((s) => phOf(s));
    return (byIdx && idx != null && list.find((s) => attr(phOf(s), 'idx') === idx)) || list.find((s) => (attr(phOf(s), 'type') ?? 'obj') === type) || list.find((s) => norm(attr(phOf(s), 'type') ?? 'obj') === norm(type)) || null;
  };

  const slides: Slide[] = [];
  for (const id of kids(kid(pres, 'sldIdLst'))) {
    const part = rels.get(id.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') ?? '');
    const sl = X(part);
    if (!part || !sl) continue;
    const lp = pkg.rel(part, 'slideLayout'), layout = X(lp), mp = lp && pkg.rel(lp, 'slideMaster'), master = X(mp);
    const th = themeOf(mp && pkg.rel(mp, 'theme'));
    const mapEl = kid(sl, 'clrMapOvr', 'overrideClrMapping') ?? kid(layout, 'clrMapOvr', 'overrideClrMapping') ?? kid(master, 'clrMap');
    const map: Record<string, string> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
    for (const a of Array.from(mapEl?.attributes ?? [])) if (!a.name.startsWith('xmlns')) map[a.name] = a.value;
    const ctx = (p: string): Ctx => ({ part: p, ...th, map });
    const txStyles = kid(master, 'txStyles');

    const placeholder = (sp: Element, from: Element): PhInfo => {
      const ph = phOf(sp), type = attr(ph, 'type') ?? 'obj', idx = attr(ph, 'idx');
      const L = ph && from === sl ? findPh(layout, type, idx, true) : null, M = ph && from !== master ? findPh(master, L ? attr(phOf(L), 'type') ?? type : type, idx, false) : null;
      const chain = [sp, L, M];
      const xf = chain.map((s) => kid(s, 'spPr', 'xfrm')).find(Boolean) ?? null;
      return { xfrm: xf, bodyPr: chain.map((s) => kid(s, 'txBody', 'bodyPr')), lst: chain.map((s) => kid(s, 'txBody', 'lstStyle')), spPr: chain.map((s) => kid(s, 'spPr')), kind: !ph ? 'other' : /^(title|ctrTitle)$/.test(type) ? 'title' : ['obj', 'body', 'subTitle'].includes(type) ? 'body' : 'other' };
    };
    const rich = (tx: Element | null, ph: PhInfo, cx: Ctx, base: Run, scale: number, shrink: number): Node => {
      const master = kid(txStyles, ph.kind === 'title' ? 'titleStyle' : ph.kind === 'body' ? 'bodyStyle' : 'otherStyle');
      const srcs = [kid(pres, 'defaultTextStyle'), master, ...ph.lst.slice().reverse()].filter(Boolean) as Element[];
      const runP = (r: Run, e: Element | null): Run => {
        if (!e) return r;
        const o = { ...r }, g = (n: string) => attr(e, n);
        if (g('sz')) o.size = round(+g('sz')! / 100 * scale, 1);
        if (g('b') != null) o.b = g('b') === '1' || g('b') === 'true';
        if (g('i') != null) o.i = g('i') === '1' || g('i') === 'true';
        if (g('u') != null) o.u = g('u') !== 'none';
        if (g('strike') != null) o.s = g('strike') !== 'noStrike';
        const bl = num(e, 'baseline');
        if (bl != null) o.va = bl > 0 ? 'super' : bl < 0 ? 'sub' : undefined;
        const f = attr(kid(e, 'latin'), 'typeface');
        if (f) o.font = f === '+mj-lt' ? cx.fonts.major : f === '+mn-lt' ? cx.fonts.minor : f;
        const c = kid(e, 'solidFill') ? color(kid(e, 'solidFill'), cx) : kid(e, 'gradFill') ? color(all(kid(e, 'gradFill')!, 'gs')[0], cx) : undefined;
        if (c) o.color = c.slice(0, 7);
        const hl = color(kid(e, 'highlight'), cx);
        if (hl) o.hl = hl.slice(0, 7);
        return o;
      };
      type PP = Para & { bullet?: string; font?: Run };
      const paraP = (p: PP, e: Element | null): PP => {
        if (!e) return p;
        const o = { ...p }, al = attr(e, 'algn');
        if (al) o.align = ({ l: 'left', ctr: 'center', r: 'right', just: 'justify' } as Record<string, string>)[al] ?? 'left';
        if (num(e, 'marL') != null) o.indent = num(e, 'marL')! / 12700;
        if (num(e, 'indent') != null) o.first = num(e, 'indent')! / 12700;
        for (const [k, n] of [['before', 'spcBef'], ['after', 'spcAft']] as const) { const pts = num(kid(e, n, 'spcPts'), 'val'), pct = num(kid(e, n, 'spcPct'), 'val'); if (pts != null) o[k] = pts / 100; else if (pct != null) o[k] = round((pct / 100000) * 18, 1); }
        const ls = num(kid(e, 'lnSpc', 'spcPct'), 'val');
        if (ls != null) o.line = round(ls / 100000 - shrink, 2);
        if (kid(e, 'buNone')) o.bullet = undefined; else if (kid(e, 'buChar')) o.bullet = 'char'; else if (kid(e, 'buAutoNum')) o.bullet = attr(kid(e, 'buAutoNum'), 'type') ?? 'arabicPeriod'; else if (kid(e, 'buBlip')) o.bullet = 'char';
        return o;
      };
      const count: Record<number, number> = {};
      const items = kids(tx, 'p').map((p) => {
        const pPr = kid(p, 'pPr'), lvl = num(pPr, 'lvl') ?? 0;
        let r: Run = { size: 18 * scale, font: cx.fonts.minor, ...base }, pp: PP = { align: 'left', before: 0, after: 0, line: 1 };
        for (const s of srcs) { const l = kid(s, `lvl${lvl + 1}pPr`) ?? null; pp = paraP(pp, l); const next = runP(r, kid(l, 'defRPr')); r = base.color && !['title', 'body'].includes(ph.kind) && s !== ph.lst[0] ? { ...next, color: base.color } : next; }
        pp = paraP(pp, pPr);
        const node: Node = { type: 'paragraph' };
        const content: Node[] = [];
        for (const e of kids(p)) {
          if (e.localName === 'br') content.push({ type: 'hardBreak' });
          if (e.localName !== 'r' && e.localName !== 'fld') continue;
          const rp = kid(e, 'rPr'), q = runP(r, rp);
          const hl = kid(rp, 'hlinkClick'), rel = hl && pkg.rels(cx.part).find((x) => x.id === attr(hl, 'id'));
          if (rel?.external) { q.link = safeHref(rel.target) ?? undefined; if (!kid(rp, 'solidFill')) q.color = cx.theme.hlink ?? q.color; }
          if (attr(e, 'type') === 'slidenum') { content.push({ type: 'slideNum', marks: marksOf(q, D) }); continue; }
          (e.textContent ? kid(e, 't')?.textContent ?? '' : '').split(/[\v\n]/).forEach((t, i) => { if (i) content.push({ type: 'hardBreak' }); if (t) content.push({ type: 'text', text: t, marks: marksOf(q, D) }); });
        }
        let list: ListInfo | undefined;
        if (pp.bullet && content.length) {
          const num1 = pp.bullet !== 'char';
          for (const k in count) if (+k > lvl) delete count[k];
          if (num1) count[lvl] = (count[lvl] ?? (num(kid(pPr, 'buAutoNum'), 'startAt') ?? 1) - 1) + 1; else delete count[lvl];
          list = { ordered: num1, level: lvl, start: count[lvl], type: /^alphaLc/.test(pp.bullet) ? 'a' : /^alphaUc/.test(pp.bullet) ? 'A' : /^romanLc/.test(pp.bullet) ? 'i' : /^romanUc/.test(pp.bullet) ? 'I' : '1' };
          pp.indent = 0; pp.first = 0;
        } else if (content.length) for (const k in count) delete count[k];
        const a = paraAttrs(pp, node, D);
        const size = content.length ? 0 : runP(r, kid(p, 'endParaRPr')).size!;
        if (size && size !== D.size) a.fontSize = size;
        if (Object.keys(a).length) node.attrs = a;
        if (content.length) node.content = joinText(content);
        return { node, list };
      });
      return { type: 'doc', content: items.length ? nestLists(items) : [{ type: 'paragraph' }] };
    };

    const themeLn = (i: number) => (i && th.themeEl ? kids(all(th.themeEl, 'lnStyleLst')[0], 'ln')[i - 1] : null);
    type Tf = { x: (v: number) => number; y: (v: number) => number; sx: number; sy: number };
    const ID: Tf = { x: (v) => v, y: (v) => v, sx: 1, sy: 1 };
    let n = 0;
    const walk = (tree: Element | null, from: Element, p: string, tf: Tf, decor: boolean, grpFill?: string | null): SlideEl[] => kids(tree).flatMap((e): SlideEl[] => {
      const cx = ctx(p), nv = e.firstElementChild;
      if (['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(e.localName)) return [];
      if (['1', 'true'].includes(attr(kid(nv, 'cNvPr'), 'hidden') ?? '')) return [];
      const geo = (x: Element | null) => {
        const o = kid(x, 'off'), s = kid(x, 'ext'), rot = Math.round((num(x, 'rot') ?? 0) / 60000);
        return { x: round(tf.x((num(o, 'x') ?? 0) / EMU)), y: round(tf.y((num(o, 'y') ?? 0) / EMU)), w: round(((num(s, 'cx') ?? 0) / EMU) * tf.sx), h: round(((num(s, 'cy') ?? 0) / EMU) * tf.sy), ...(rot ? { rot } : {}), ...(attr(x, 'flipH') === '1' ? { flipH: true } : {}), ...(attr(x, 'flipV') === '1' ? { flipV: true } : {}) };
      };
      const base = { id: `${p}#${n++}`, raw: toXml(e), part: p };
      switch (e.localName) {
        case 'grpSp': {
          const x = kid(e, 'grpSpPr', 'xfrm'), g = geo(x), co = kid(x, 'chOff'), ce = kid(x, 'chExt');
          const sx = ce && num(ce, 'cx') ? g.w / (num(ce, 'cx')! / EMU) : 1, sy = ce && num(ce, 'cy') ? g.h / (num(ce, 'cy')! / EMU) : 1;
          const ox = (num(co, 'x') ?? 0) / EMU, oy = (num(co, 'y') ?? 0) / EMU;
          return walk(e, from, p, { x: (v) => g.x + (v - ox) * sx, y: (v) => g.y + (v - oy) * sy, sx, sy }, decor, fillOf(kid(e, 'grpSpPr'), cx, pkg));
        }
        case 'pic': {
          const id = attr(kid(e, 'blipFill', 'blip'), 'embed'), rel = pkg.rels(p).find((r) => r.id === id), b = rel && pkg.bytes(rel.target);
          const ph = placeholder(e, from), g = geo(ph.xfrm);
          if (!b || /\.(emf|wmf|tiff?)$/i.test(rel!.target)) return [{ ...base, ...g, type: 'raw', label: 'Picture' }];
          return [{ ...base, ...g, type: 'image', src: dataUrl(rel!.target, b) }];
        }
        case 'graphicFrame': {
          const g = geo(kid(e, 'xfrm')), tbl = all(e, 'tbl')[0];
          const cid = chartRid(e), part = cid && pkg.rels(p).find((r) => r.id === cid)?.target;
          if (part) { try { const chart = readChart(pkg.xml(part), { ...cx.theme, ...Object.fromEntries(Object.entries(map).map(([k, v]) => [k, cx.theme[v]])) }, 18); if (chart) return [{ ...base, ...g, type: 'chart', chart }]; } catch { /* shown as a placeholder */ } }
          if (!tbl) return [{ ...base, ...g, type: 'raw', label: /chart/.test(attr(all(e, 'graphicData')[0], 'uri') ?? '') ? 'Chart' : /diagram/.test(attr(all(e, 'graphicData')[0], 'uri') ?? '') ? 'SmartArt' : 'Embedded object' }];
          const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((c) => Math.round((num(c, 'w') ?? 0) / EMU));
          const pr = kid(tbl, 'tblPr'), first = attr(pr, 'firstRow') === '1', band = attr(pr, 'bandRow') === '1', plain = attr(kid(pr, 'tableStyleId'), 'val') === null && !/5C22544A/i.test(kid(pr, 'tableStyleId')?.textContent ?? '');
          const accent = cx.theme.accent1 ?? '#4472c4';
          const rows = kids(tbl, 'tr').map((r, ri): Node => ({
            type: 'tableRow', content: kids(r, 'tc').flatMap((c, ci): Node[] => {
              if (attr(c, 'hMerge') === '1' || attr(c, 'vMerge') === '1') return [];
              const cs = num(c, 'gridSpan') ?? 1, head = first && ri === 0 && !plain;
              const f = fillOf(kid(c, 'tcPr'), cx, pkg), bg = f === undefined ? (plain ? null : head ? accent : band ? mix(accent, '#ffffff', ri % 2 ? 0.8 : 0.9) : null) : f;
              const tb = rich(kid(c, 'txBody'), { xfrm: null, bodyPr: [], lst: [], spPr: [], kind: 'other' }, cx, { color: head ? cx.theme[map.bg1] : cx.theme[map.tx1] ?? '#000000', b: head }, 1, 0);
              return [{ type: 'tableCell', attrs: { colspan: cs, rowspan: num(c, 'rowSpan') ?? 1, colwidth: cols.slice(ci, ci + cs), background: hex(bg) ?? null }, content: tb.content }];
            }),
          }));
          return [{ ...base, ...g, type: 'table', doc: { type: 'doc', content: [{ type: 'table', content: rows.filter((r) => r.content!.length) }] } }];
        }
        case 'AlternateContent': {
          const x = all(e, 'xfrm')[0];
          if (!x) return [];
          return [{ ...base, ...geo(x), type: 'raw', label: 'Object' }];
        }
        case 'sp': case 'cxnSp': {
          const phEl = phOf(e);
          if (decor && phEl) return [];
          const ph = placeholder(e, from), g = geo(ph.xfrm), sp = kid(e, 'spPr'), style = kid(e, 'style');
          if (!ph.xfrm) return [];
          const prst = attr(kid(sp, 'prstGeom'), 'prst') ?? 'rect', cust = kid(sp, 'custGeom');
          let shape: ShapeKind = SHAPES[prst] ?? (/Connector/.test(prst) ? 'line' : 'rect'), path: string | undefined;
          if (PATHS[prst]) { shape = 'path'; path = PATHS[prst]; }
          if (cust) {
            shape = 'path';
            path = kids(kid(cust, 'pathLst'), 'path').map((q) => {
              const W = num(q, 'w') || (num(kid(ph.xfrm, 'ext'), 'cx') ?? 1), H = num(q, 'h') || (num(kid(ph.xfrm, 'ext'), 'cy') ?? 1);
              const pt = (z: Element) => kids(z, 'pt').map((k) => `${round(((num(k, 'x') ?? 0) / W) * 100)} ${round(((num(k, 'y') ?? 0) / H) * 100)}`).join(' ');
              return kids(q).map((z) => ({ moveTo: 'M' + pt(z), lnTo: 'L' + pt(z), cubicBezTo: 'C' + pt(z), quadBezTo: 'Q' + pt(z), close: 'Z' } as Record<string, string>)[z.localName] ?? '').join('');
            }).join('');
          }
          const refFill = kid(style, 'fillRef'), refLn = kid(style, 'lnRef');
          let fill = ph.spPr.map((s) => fillOf(s, cx, pkg)).find((f) => f !== undefined);
          if (kid(sp, 'grpFill')) fill = grpFill;
          if (fill === undefined && refFill && attr(refFill, 'idx') !== '0') fill = color(refFill, cx);
          const ln = ph.spPr.map((s) => kid(s, 'ln')).find(Boolean) ?? null;
          let stroke = fillOf(ln, cx, pkg);
          if (stroke === undefined && refLn && attr(refLn, 'idx') !== '0') stroke = color(refLn, cx);
          const st = hex(stroke) ?? (stroke?.includes('gradient') ? /#[0-9a-f]{6}/.exec(stroke)?.[0] : undefined);
          const tx = kid(e, 'txBody');
          const bp = (nm: string) => ph.bodyPr.map((b) => attr(b, nm)).find((v) => v != null);
          const na = ph.bodyPr.map((b) => kid(b, 'normAutofit')).find(Boolean);
          const fc = color(kid(style, 'fontRef'), cx);
          const doc = rich(tx, ph, cx, { color: fc ?? cx.theme[map.tx1] ?? '#000000' }, (num(na, 'fontScale') ?? 100000) / 100000, (num(na, 'lnSpcReduction') ?? 0) / 100000);
          const anc = bp('anchor');
          return [{
            ...base, ...g, type: 'shape', shape, ...(path ? { path } : {}), ...(fill && shape !== 'line' ? { fill } : {}), ...(st ? { stroke: st, strokeW: round(Math.max(0.75, (num(ln, 'w') ?? num(themeLn(num(refLn, 'idx') ?? 0), 'w') ?? 9525) / EMU), 1) } : {}),
            doc, anchor: anc === 'ctr' ? 'middle' : anc === 'b' ? 'bottom' : 'top', inset: (['lIns', 'tIns', 'rIns', 'bIns'] as const).map((k, i) => round(+(bp(k) ?? [91440, 45720, 91440, 45720][i]) / EMU)) as any,
            ...(phEl ? { label: ph.kind === 'title' ? 'Title' : ph.kind === 'body' ? 'Text' : attr(phEl, 'type') ?? 'Text' } : {}),
          }];
        }
        default: return [];
      }
    });

    let bg: string | undefined;
    for (const [d, p] of [[sl, part], [layout, lp], [master, mp]] as const) {
      const b = kid(d, 'cSld', 'bg');
      if (!b) continue;
      const cx = ctx(p!), ref = kid(b, 'bgRef');
      bg = fillOf(kid(b, 'bgPr'), cx, pkg) ?? undefined;
      if (ref) {
        const col = color(ref, cx), i = (num(ref, 'idx') ?? 1001) - 1001;
        const def = th.themeEl ? kids(all(th.themeEl, 'bgFillStyleLst')[0])[i] : null;
        if (def && def.localName !== 'solidFill') { const wrap = parseXml(`<x ${NS}>${toXml(def)}</x>`).documentElement; bg = fillOf(wrap, { ...cx, part: pkg.rel(mp!, 'theme') ?? '' }, pkg, col) ?? undefined; }
        bg ??= col;
      }
      if (bg) break;
    }
    const show = (e: Element | null) => !['0', 'false'].includes(attr(e, 'showMasterSp') ?? '1');
    const decor = [...(show(sl) && show(layout) && mp ? walk(kid(master, 'cSld', 'spTree'), master!, mp, ID, true) : []), ...(show(sl) && lp ? walk(kid(layout, 'cSld', 'spTree'), layout!, lp, ID, true) : [])].map(({ raw: _r, ...d }) => d);
    n = 0;
    const notes = notesText(X(pkg.rel(part, 'notesSlide'))), transition = moveOf(sl);
    slides.push({ id: part, part, ...(notes ? { notes } : {}), ...(transition ? { transition } : {}), bg: bg ?? '#ffffff', ...(decor.length ? { decor } : {}), els: walk(kid(sl, 'cSld', 'spTree'), sl, part, ID, false) });
  }
  return { data: { kind: 'slides', w: round(w), h: round(h), slides: slides.length ? slides : [{ id: uid(), bg: '#ffffff', els: [] }] }, lossy: [] };
}

/* ---------- writing ---------- */

function blankPptx(d: SlidesData): Pkg {
  const t = CT + 'presentationml.';
  const M = 'ppt/slideMasters/slideMaster1.xml', L = 'ppt/slideLayouts/slideLayout1.xml', T = 'ppt/theme/theme1.xml', main = 'ppt/presentation.xml';
  const p = Pkg.blank(main, t + 'presentation.main+xml', { [M]: t + 'slideMaster+xml', [L]: t + 'slideLayout+xml', [T]: CT + 'theme+xml' });
  const tree = '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>';
  const mid = p.addRel(main, 'slideMaster', M);
  p.addRel(main, 'theme', T);
  const lid = p.addRel(M, 'slideLayout', L);
  p.addRel(M, 'theme', T);
  p.addRel(L, 'slideMaster', M);
  p.set(main, `${XML_HEAD}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="${mid}"/></p:sldMasterIdLst><p:sldIdLst/><p:sldSz cx="${Math.round(d.w * EMU)}" cy="${Math.round(d.h * EMU)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  p.set(M, `${XML_HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>${tree}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="${lid}"/></p:sldLayoutIdLst></p:sldMaster>`);
  p.set(L, `${XML_HEAD}<p:sldLayout ${NS} type="blank"><p:cSld name="Blank">${tree}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
  const c = (n: string, v: string) => `<a:${n}><a:srgbClr val="${v}"/></a:${n}>`, solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>', font = '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>', ln = `<a:ln w="9525">${solid}</a:ln>`, ef = '<a:effectStyle><a:effectLst/></a:effectStyle>';
  p.set(T, `${XML_HEAD}<a:theme ${NS} name="Lonewalker"><a:themeElements><a:clrScheme name="Lonewalker">${c('dk1', '000000')}${c('lt1', 'FFFFFF')}${c('dk2', '1F3A5F')}${c('lt2', 'EEF1F5')}${c('accent1', '2B6CB0')}${c('accent2', '2F855A')}${c('accent3', 'C05621')}${c('accent4', 'B7791F')}${c('accent5', '6B46C1')}${c('accent6', '4A5568')}${c('hlink', '0563C1')}${c('folHlink', '954F72')}</a:clrScheme><a:fontScheme name="Lonewalker"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont></a:fontScheme><a:fmtScheme name="Lonewalker"><a:fillStyleLst>${solid.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${ln.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${ef.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${solid.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`);
  return p;
}

export async function writePptx(d: SlidesData, origin?: Uint8Array, ext = 'pptx'): Promise<Uint8Array> {
  const pkg = origin ? await Pkg.open(origin) : blankPptx(d);
  const before = origin ? new Map((await readPptx(origin)).data.slides.map((s) => [s.part!, s])) : new Map<string, Slide>();
  const main = pkg.rel('', 'officeDocument') ?? 'ppt/presentation.xml';
  const pres = pkg.xml(main)!, root = pres.documentElement;
  let nid = 1000;
  const books = new Map<Chart, Uint8Array>();
  for (const s of d.slides) for (const e of [...(s.decor ?? []), ...s.els]) if (e.chart) books.set(e.chart, await chartBook(e.chart));
  const E = (v: number) => Math.round(v * EMU);
  const media = new Map<string, string>();

  const image = (part: string, src: string): string | null => {
    const im = parseDataUrl(src);
    if (!im) return null;
    let path = media.get(src);
    if (!path) { path = pkg.free('ppt/media/image', '.' + im.ext); pkg.set(path, im.bytes); pkg.addExt(im.ext, im.mime); media.set(src, path); }
    return pkg.addRel(part, 'image', path);
  };
  const clr = (c: string) => `<a:srgbClr val="${c.slice(1, 7).toUpperCase()}">${c.length > 7 ? `<a:alpha val="${Math.round((parseInt(c.slice(7, 9), 16) / 255) * 100000)}"/>` : ''}</a:srgbClr>`;
  const fill = (part: string, f: string | undefined): string => {
    if (!f) return '<a:noFill/>';
    if (f.startsWith('url(')) { const id = image(part, /url\("(.*?)"\)/s.exec(f)?.[1] ?? ''); return id ? `<a:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>` : '<a:noFill/>'; }
    if (f.includes('gradient')) {
      const stops = [...f.matchAll(/(#[0-9a-f]{6,8})(?: ([\d.]+)%)?/gi)], ang = /([\d.]+)deg/.exec(f);
      return `<a:gradFill>${`<a:gsLst>${stops.map((s, i) => `<a:gs pos="${Math.round((s[2] != null ? +s[2] : (i / Math.max(1, stops.length - 1)) * 100) * 1000)}">${clr(s[1])}</a:gs>`).join('')}</a:gsLst>`}${f.startsWith('radial') ? '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>' : `<a:lin ang="${((((ang ? +ang[1] : 180) - 90 + 360) % 360) * 60000) | 0}" scaled="0"/>`}</a:gradFill>`;
    }
    return `<a:solidFill>${clr(/^#[0-9a-f]{6}([0-9a-f]{2})?$/i.test(f) ? f : hex(f) ?? '#ffffff')}</a:solidFill>`;
  };
  const rPr = (tag: string, r: Run, part: string) => {
    const href = r.link && safeHref(r.link);
    return `<a:${tag} lang="en-US" sz="${Math.round(r.size! * 100)}" b="${+!!r.b}" i="${+!!r.i}" u="${r.u ? 'sng' : 'none'}" strike="${r.s ? 'sngStrike' : 'noStrike'}"${r.va ? ` baseline="${r.va === 'sub' ? -25000 : 30000}"` : ''}><a:solidFill>${clr(r.color!)}</a:solidFill>${r.hl ? `<a:highlight>${clr(r.hl)}</a:highlight>` : ''}<a:latin typeface="${esc(r.font)}"/><a:cs typeface="${esc(r.font)}"/>${href && !href.startsWith('#') ? `<a:hlinkClick r:id="${pkg.addRel(part, 'hyperlink', href, true)}"/>` : ''}</a:${tag}>`;
  };
  const paras = (doc: Node | undefined, part: string): string => {
    const out = flattenLists(doc?.content ?? []).filter((x) => x.node.type !== 'table').map(({ node, list }) => {
      const nd = node.type === 'codeBlock' ? { ...node, content: node.content?.map((c) => ({ ...c, marks: [{ type: 'code' }] })) } : node;
      const w = paraOf(nd, D), b = baseFor(nd, D), lvl = list?.level ?? 0;
      const ind = list ? `marL="${342900 + lvl * 457200}" indent="${list.first ? -342900 : 0}"${lvl ? ` lvl="${lvl}"` : ''}` : `marL="${Math.round(w.indent * 12700)}" indent="${Math.round(w.first * 12700)}"`;
      const bu = list?.first ? (list.ordered ? `<a:buFont typeface="+mj-lt"/><a:buAutoNum type="${({ a: 'alphaLcPeriod', A: 'alphaUcPeriod', i: 'romanLcPeriod', I: 'romanUcPeriod' } as Record<string, string>)[list.type] ?? 'arabicPeriod'}"${list.start > 1 ? ` startAt="${list.start}"` : ''}/>` : '<a:buFont typeface="Arial"/><a:buChar char="•"/>') : '<a:buNone/>';
      const pPr = `<a:pPr ${ind} algn="${{ left: 'l', center: 'ctr', right: 'r', justify: 'just' }[w.align] ?? 'l'}"><a:lnSpc><a:spcPct val="${Math.round(w.line * 100000)}"/></a:lnSpc><a:spcBef><a:spcPts val="${Math.round(w.before * 100)}"/></a:spcBef><a:spcAft><a:spcPts val="${Math.round(w.after * 100)}"/></a:spcAft>${bu}</a:pPr>`;
      const runs = (nd.content ?? []).map((c) => (c.type === 'text' ? `<a:r>${rPr('rPr', runOf(c.marks, b), part)}<a:t>${esc(c.text)}</a:t></a:r>` : c.type === 'hardBreak' ? '<a:br/>' : c.type === 'slideNum' ? `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">${rPr('rPr', runOf(c.marks, b), part)}<a:t>‹#›</a:t></a:fld>` : '')).join('');
      return `<a:p>${pPr}${runs}${runs ? '' : rPr('endParaRPr', { color: b.color, size: b.size, font: b.font }, part)}</a:p>`;
    });
    return out.join('') || '<a:p/>';
  };
  const xfrm = (e: SlideEl, tag = 'a:xfrm') => `<${tag}${e.rot ? ` rot="${Math.round((((e.rot % 360) + 360) % 360) * 60000)}"` : ''}${e.flipH ? ' flipH="1"' : ''}${e.flipV ? ' flipV="1"' : ''}><a:off x="${E(e.x)}" y="${E(e.y)}"/><a:ext cx="${Math.max(0, E(e.w))}" cy="${Math.max(0, E(e.h))}"/></${tag}>`;
  const geom = (e: SlideEl) => {
    if (e.shape === 'path') {
      const cmds = [...(e.path ?? '').matchAll(/([MLCQZ])([^MLCQZ]*)/g)].map(([, c, a]) => {
        const v = (a.match(/-?[\d.]+/g) ?? []).map((x) => Math.round(+x * 1000)), pts = Array.from({ length: v.length >> 1 }, (_, i) => `<a:pt x="${v[i * 2]}" y="${v[i * 2 + 1]}"/>`).join('');
        return c === 'Z' ? '<a:close/>' : `<a:${{ M: 'moveTo', L: 'lnTo', C: 'cubicBezTo', Q: 'quadBezTo' }[c as 'M']}>${pts}</a:${{ M: 'moveTo', L: 'lnTo', C: 'cubicBezTo', Q: 'quadBezTo' }[c as 'M']}>`;
      }).join('');
      return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100000" h="100000">${cmds}</a:path></a:pathLst></a:custGeom>`;
    }
    return `<a:prstGeom prst="${e.shape ?? 'rect'}"><a:avLst/></a:prstGeom>`;
  };
  const line = (e: SlideEl) => (e.stroke ? `<a:ln w="${E(e.strokeW ?? 1)}"><a:solidFill>${clr(hex(e.stroke)!)}</a:solidFill></a:ln>` : '<a:ln><a:noFill/></a:ln>');
  const bodyPr = (e: SlideEl) => { const i = e.inset ?? [10, 5, 10, 5]; return `<a:bodyPr wrap="square" lIns="${E(i[0])}" tIns="${E(i[1])}" rIns="${E(i[2])}" bIns="${E(i[3])}" anchor="${{ top: 't', middle: 'ctr', bottom: 'b' }[e.anchor ?? 'top']}"><a:noAutofit/></a:bodyPr>`; };

  const table = (e: SlideEl, part: string) => {
    const t = e.doc!.content![0], rows = t.content ?? [], grid: { cell: Node; h: boolean; v: boolean }[][] = rows.map(() => []);
    rows.forEach((r, ri) => { let c = 0; for (const cell of r.content ?? []) { while (grid[ri][c]) c++; const cs = cell.attrs?.colspan ?? 1, rs = cell.attrs?.rowspan ?? 1; for (let y = 0; y < rs && ri + y < rows.length; y++) for (let x = 0; x < cs; x++) grid[ri + y][c + x] = { cell, h: x > 0, v: y > 0 }; c += cs; } });
    const n = Math.max(1, ...grid.map((g) => g.length)), ws: number[] = Array(n).fill(0);
    for (const g of grid) g.forEach((q, i) => { if (q && !q.h && !q.v) (q.cell.attrs?.colwidth ?? []).forEach((v: number, k: number) => (ws[i + k] ||= v)); });
    const sum = ws.every(Boolean) ? ws.reduce((a, b) => a + b, 0) : 0, W = ws.map((v) => (sum ? (v / sum) * e.w : e.w / n));
    const bd = ['lnL', 'lnR', 'lnT', 'lnB'].map((k) => `<a:${k} w="6350"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:${k}>`).join('');
    return `<a:tbl><a:tblPr/><a:tblGrid>${W.map((v) => `<a:gridCol w="${E(v)}"/>`).join('')}</a:tblGrid>${grid.map((g) => `<a:tr h="${E(e.h / rows.length)}">${Array.from({ length: n }, (_, i) => {
      const q = g[i];
      if (!q) return `<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr>${bd}</a:tcPr></a:tc>`;
      const a = q.cell.attrs ?? {}, cs = a.colspan ?? 1, rs = a.rowspan ?? 1, lead = !q.h && !q.v;
      return `<a:tc${cs > 1 && !q.h ? ` gridSpan="${cs}"` : ''}${rs > 1 && !q.v ? ` rowSpan="${rs}"` : ''}${q.h ? ' hMerge="1"' : ''}${q.v ? ' vMerge="1"' : ''}><a:txBody><a:bodyPr/>${lead ? paras({ type: 'doc', content: q.cell.content }, part) : '<a:p/>'}</a:txBody><a:tcPr>${bd}${a.background ? fill(part, a.background) : '<a:noFill/>'}</a:tcPr></a:tc>`;
    }).join('')}</a:tr>`).join('')}</a:tbl>`;
  };
  const fresh = (e: SlideEl, part: string): string => {
    const id = nid++, nv = `<p:cNvPr id="${id}" name="${esc(e.label ?? (e.type === 'image' ? 'Picture' : e.type === 'table' ? 'Table' : e.type === 'chart' ? 'Chart' : 'Shape'))} ${id}"/>`;
    if (e.type === 'image') { const r = image(part, e.src ?? ''); return r ? `<p:pic><p:nvPicPr>${nv}<p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${r}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(e)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` : ''; }
    if (e.type === 'table') return `<p:graphicFrame><p:nvGraphicFramePr>${nv}<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm({ ...e, rot: 0 }, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${table(e, part)}</a:graphicData></a:graphic></p:graphicFrame>`;
    if (e.type === 'chart') return `<p:graphicFrame><p:nvGraphicFramePr>${nv}<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm({ ...e, rot: 0 }, 'p:xfrm')}${chartGraphic(pkg.addRel(part, 'chart', addChart(pkg, 'ppt', e.chart!, books.get(e.chart!))))}</p:graphicFrame>`;
    if (e.type === 'raw') return '';
    if (e.shape === 'line') return `<p:cxnSp><p:nvCxnSpPr>${nv}<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(e)}${geom(e)}${line(e)}</p:spPr></p:cxnSp>`;
    return `<p:sp><p:nvSpPr>${nv}<p:cNvSpPr${!e.fill && !e.stroke ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(e)}${geom(e)}${fill(part, e.fill)}${line(e)}</p:spPr><p:txBody>${bodyPr(e)}<a:lstStyle/>${paras(e.doc, part)}</p:txBody></p:sp>`;
  };
  /** Change only what the user changed on a shape that came from the file. */
  const patch = (e: SlideEl, o: SlideEl, part: string): string => {
    const x = parseXml(e.raw!).documentElement, dx = x.ownerDocument;
    const eq = (...k: (keyof SlideEl)[]) => k.every((n) => JSON.stringify(e[n]) === JSON.stringify(o[n]));
    const frag = (xml: string) => dx.importNode(parseXml(`<x ${NS}>${xml}</x>`).documentElement.firstElementChild!, true);
    // Raw shapes from a group carry group-relative positions, so always write the slide position.
    const holder = x.localName === 'graphicFrame' ? x : kid(x, 'spPr');
    if (x.localName === 'AlternateContent') {
      for (const f of all(x, 'xfrm')) { const off = kid(f, 'off'), ex = kid(f, 'ext'); off?.setAttribute('x', String(E(e.x))); off?.setAttribute('y', String(E(e.y))); ex?.setAttribute('cx', String(E(e.w))); ex?.setAttribute('cy', String(E(e.h))); }
    } else if (holder) {
      const old = kid(holder, 'xfrm'), had = !!old;
      if (had || !eq('x', 'y', 'w', 'h', 'rot')) { const nx = frag(xfrm(e, x.localName === 'graphicFrame' ? 'p:xfrm' : 'a:xfrm')); if (old) holder.replaceChild(nx, old); else holder.insertBefore(nx, holder.firstChild); }
    }
    if (e.type === 'shape' && holder) {
      if (!eq('fill')) { for (const f of kids(holder)) if (/Fill$/.test(f.localName)) f.remove(); const g = kid(holder, 'prstGeom') ?? kid(holder, 'custGeom') ?? kid(holder, 'xfrm'); holder.insertBefore(frag(fill(part, e.fill)), g ? g.nextSibling : holder.firstChild); }
      if (!eq('stroke', 'strokeW')) { const l = kid(holder, 'ln'), nx = frag(line(e)); if (l) holder.replaceChild(nx, l); else holder.insertBefore(nx, kids(holder).find((k) => ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(k.localName)) ?? null); }
      if (!eq('doc', 'anchor')) {
        let tb = kid(x, 'txBody');
        if (!tb && x.localName === 'sp') { tb = frag(`<p:txBody>${bodyPr(e)}<a:lstStyle/></p:txBody>`); x.insertBefore(tb, kid(x, 'extLst')); }
        if (tb) {
          if (!eq('anchor')) kid(tb, 'bodyPr')?.setAttribute('anchor', { top: 't', middle: 'ctr', bottom: 'b' }[e.anchor ?? 'top']);
          if (!eq('doc')) {
            const na = kid(tb, 'bodyPr', 'normAutofit');
            na?.removeAttribute('fontScale'); na?.removeAttribute('lnSpcReduction');
            for (const p of kids(tb, 'p')) p.remove();
            for (const p of kids(parseXml(`<x ${NS}>${paras(e.doc, part)}</x>`).documentElement)) tb.appendChild(dx.importNode(p, true));
          }
        }
      }
    }
    if (e.type === 'table' && !eq('doc')) { const t = all(x, 'tbl')[0]; t.parentNode!.replaceChild(frag(table(e, part)), t); }
    if ((e.type === 'image' && !eq('src')) || (e.type === 'chart' && !eq('chart'))) return fresh(e, part);
    return toXml(x);
  };

  const list = kid(root, 'sldIdLst') ?? (() => { const l = pres.createElementNS(P, 'p:sldIdLst'); root.insertBefore(l, kid(root, 'sldSz')); return l; })();
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const mrels = pkg.rels(main), oldIds = new Map(kids(list).map((e) => [mrels.find((r) => r.id === e.getAttributeNS(R, 'id'))?.target ?? '', e]));
  let next = Math.max(255, ...kids(list).map((e) => num(e, 'id') ?? 0)) + 1;
  const layout = [...pkg.files.keys()].filter((f) => /slideLayouts\/slideLayout\d+\.xml$/.test(f)).sort((a, b) => +/(\d+)\.xml$/.exec(a)![1] - +/(\d+)\.xml$/.exec(b)![1]);
  const blank = layout.find((l) => pkg.xml(l)?.documentElement.getAttribute('type') === 'blank') ?? layout[layout.length - 1];
  const order: Element[] = [], used = new Set<string>();
  /** PowerPoint wants a master behind every notes page. */
  const notesMaster = (): string => {
    const have = pkg.rel(main, 'notesMaster');
    if (have) return have;
    const M = 'ppt/notesMasters/notesMaster1.xml', T = pkg.free('ppt/theme/theme', '.xml'), from = [...pkg.files.keys()].find((f) => /ppt\/theme\/theme\d+\.xml$/.test(f))!;
    pkg.set(T, pkg.text(from)!); pkg.addType(T, CT + 'theme+xml');
    pkg.set(M, `${XML_HEAD}<p:notesMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>Notes</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle></p:notesMaster>`);
    pkg.addType(M, CT + 'presentationml.notesMaster+xml'); pkg.addRel(M, 'theme', T);
    const l = pres.createElementNS(P, 'p:notesMasterIdLst'), e = pres.createElementNS(P, 'p:notesMasterId');
    e.setAttributeNS(R, 'r:id', pkg.addRel(main, 'notesMaster', M)); l.appendChild(e);
    root.insertBefore(l, kid(root, 'sldMasterIdLst')!.nextSibling);
    return M;
  };
  /** Notes and the way a slide arrives, when they changed. */
  const extras = (s: Slide, part: string, was?: Slide) => {
    if ((s.transition ?? '') !== (was?.transition ?? '')) {
      const dx = pkg.xml(part)!, sld = dx.documentElement;
      moves(sld).forEach((e) => e.remove());
      if (s.transition) sld.insertBefore(dx.importNode(parseXml(`<x ${NS}><p:transition spd="med">${{ fade: '<p:fade/>', push: '<p:push dir="l"/>', wipe: '<p:wipe dir="r"/>', cover: '<p:cover dir="l"/>' }[s.transition]}</p:transition></x>`).documentElement.firstElementChild!, true), kids(sld).find((e) => ['timing', 'extLst'].includes(e.localName)) ?? null);
      pkg.set(part, dx);
    }
    const np = pkg.rel(part, 'notesSlide'), root0 = np ? pkg.xml(np) : undefined, box = notesBox(root0?.documentElement);
    if ((s.notes ?? '').trim() === (np ? notesText(root0?.documentElement) : '')) return;
    const ps = (s.notes ?? '').trim().split('\n').map((l) => `<a:p>${l ? `<a:r><a:rPr/><a:t>${esc(l)}</a:t></a:r>` : ''}</a:p>`).join('');
    if (box) {
      const tb = kid(box, 'txBody')!;
      kids(tb, 'p').forEach((p) => p.remove());
      for (const p of kids(parseXml(`<x ${NS}>${ps}</x>`).documentElement)) tb.appendChild(root0!.importNode(p, true));
      return pkg.set(np!, root0!);
    }
    if (np) pkg.removeRel(part, pkg.rels(part).find((r) => r.type === 'notesSlide')!.id);
    const N = pkg.free('ppt/notesSlides/notesSlide', '.xml'), M = notesMaster();
    pkg.set(N, `${XML_HEAD}<p:notes ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${ps}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`);
    pkg.addType(N, CT + 'presentationml.notesSlide+xml'); pkg.addRel(N, 'notesMaster', M); pkg.addRel(N, 'slide', part); pkg.addRel(part, 'notesSlide', N);
  };
  for (const s of d.slides) {
    const o = s.part ? before.get(s.part) : undefined;
    let part = s.part && o ? s.part : '', el = part ? oldIds.get(part) : undefined;
    if (o && !used.has(part)) {
      used.add(part);
      order.push(el!);
      if (JSON.stringify([s.bg, s.els]) === JSON.stringify([o.bg, o.els])) { extras(s, part, o); continue; } // otherwise untouched: keep the slide exactly
    } else {
      const src = part;
      part = pkg.free('ppt/slides/slide', '.xml');
      if (o) {
        pkg.set(part, pkg.text(src)!);
        // A copy shares media and layout but not notes or comments.
        const rd = pkg.xml(relPath(src));
        if (rd) { for (const r of kids(rd.documentElement)) { if (/notesSlide|comments/i.test(attr(r, 'Type') ?? '')) r.remove(); } pkg.set(relPath(part), rd); cloneCharts(pkg, part); }
      } else {
        pkg.set(part, `${XML_HEAD}<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
        pkg.addRel(part, 'slideLayout', blank);
      }
      pkg.addType(part, CT + 'presentationml.slide+xml');
      el = pres.createElementNS(P, 'p:sldId');
      el.setAttribute('id', String(next++));
      el.setAttributeNS(R, 'r:id', pkg.addRel(main, 'slide', part));
      order.push(el);
      // Relationship ids inside copied XML point at the copy's own (identical) relationships.
    }
    const dx = pkg.xml(part)!, sld = dx.documentElement, c = kid(sld, 'cSld')!, tree = kid(c, 'spTree')!;
    if (!o || s.bg !== o.bg) {
      kid(c, 'bg')?.remove();
      c.insertBefore(dx.importNode(parseXml(`<x ${NS}><p:bg><p:bgPr>${fill(part, s.bg)}<a:effectLst/></p:bgPr></p:bg></x>`).documentElement.firstElementChild!, true), c.firstChild);
    }
    const drawn = new Set<string>();
    const body = s.els.map((e) => { const was = o && e.raw && e.part === s.part ? o.els.find((q) => q.id === e.id) ?? o.els.find((q) => q.raw === e.raw) : undefined; const copy = was && e.type === 'chart' && drawn.has(e.raw!); if (e.raw) drawn.add(e.raw); return was && !copy ? patch(e, was, part) : fresh(e, part); }).join('');
    for (const k of kids(tree)) if (!['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(k.localName)) k.remove();
    tree.insertBefore(dx.createTextNode('@@TREE@@'), kid(tree, 'extLst'));
    // Animations refer to shape ids; drop them only if a target is gone.
    let xml = toXml(sld).replace('@@TREE@@', () => body);
    const ids = new Set([...xml.matchAll(/cNvPr id="(\d+)"/g)].map((m) => m[1]));
    if ([...xml.matchAll(/spTgt spid="(\d+)"/g)].some((m) => !ids.has(m[1]))) xml = xml.replace(/<p:timing[\s\S]*?<\/p:timing>/, '');
    // Shape ids must be unique within a slide (duplicated shapes carry the same one).
    const seen = new Set<string>();
    xml = xml.replace(/(cNvPr id=")(\d+)(")/g, (m, a, id, z) => { if (!seen.has(id)) { seen.add(id); return m; } const q = String(nid++); seen.add(q); return a + q + z; });
    pkg.set(part, XML_HEAD + xml);
    dropCharts(pkg, part);
    extras(s, part, o);
  }
  for (const [part, e] of oldIds) if (part && !used.has(part)) {
    const rid = e.getAttributeNS(R, 'id')!, notes = pkg.rel(part, 'notesSlide');
    if (notes) pkg.delete(notes);
    pkg.set(part, '');
    dropCharts(pkg, part);
    pkg.removeRel(main, rid);
    pkg.delete(part);
  }
  while (list.firstChild) list.removeChild(list.firstChild);
  for (const e of order) list.appendChild(e);
  if (origin && used.size < oldIds.size) for (const s of all(pres, 'sectionLst')) s.parentElement?.remove(); // sections would point at deleted slides
  pkg.set(main, pres);
  setOfficeType(pkg, main, 'powerpoint', ext);
  return pkg.save();
}
