/** Frozen panes, filters, colour rules, typing limits and notes in .xlsx files. */
import { operandText } from '../sheet/rules';
import { a1, parseA1, parseRange } from '../sheet/formula';
import type { CellStyle, Cond, Merge, Sheet, Valid } from '../types';
import { CT, type Pkg } from './pkg';
import { all, attr, esc, kid, kids, num, parseXml, toXml, XML_HEAD } from './xml';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** Children of a worksheet, in the only order Excel accepts. */
const ORDER = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'drawingHF', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
export const nextOf = (x: Element, name: string) => kids(x).find((k) => ORDER.indexOf(k.localName) > ORDER.indexOf(name)) ?? null;
const put = (x: Element, xml: string) => { const e = x.ownerDocument.importNode(parseXml(xml).documentElement, true); x.insertBefore(e, nextOf(x, e.localName)); return e; };

const CMP: Record<string, string> = { greaterThan: '>', lessThan: '<', greaterThanOrEqual: '>=', lessThanOrEqual: '<=', equal: '=', notEqual: '<>', between: 'between', notBetween: 'outside' };
const CMP_OUT = Object.fromEntries(Object.entries(CMP).map(([k, v]) => [v, k]));
const VALID: Record<string, Valid['kind']> = { list: 'list', whole: 'whole', decimal: 'decimal', date: 'date', textLength: 'length' };
const ranges = (s: string | null | undefined): Merge[] => (s ?? '').trim().split(/\s+/).map(parseRange).filter((q): q is Merge => !!q);
const sqref = (l: Merge[]) => l.map((q) => a1(q.r1, q.c1) + (q.r1 !== q.r2 || q.c1 !== q.c2 ? ':' + a1(q.r2, q.c2) : '')).join(' ');
const yes = (e: Element | null | undefined, n: string) => ['1', 'true'].includes(attr(e, n) ?? '');

/** Null for the kinds we keep but don't show. */
function readRule(r: Element, at: Merge[], color: (e: Element | null) => string | undefined, dxfs: CellStyle[]): Cond | null {
  const f = kids(r, 'formula').map((x) => x.textContent ?? ''), id = num(r, 'dxfId'), base = { at, ...(id != null ? { style: dxfs[id] ?? {} } : {}), ...(yes(r, 'stopIfTrue') ? { stop: true } : {}) };
  switch (attr(r, 'type')) {
    case 'cellIs': { const op = CMP[attr(r, 'operator') ?? '']; return op && f[0] ? { ...base, kind: 'cell', op, a: f[0], ...(f[1] ? { b: f[1] } : {}) } : null; }
    case 'expression': return f[0] ? { ...base, kind: 'formula', a: f[0] } : null;
    case 'containsText': return attr(r, 'text') ? { ...base, kind: 'text', a: attr(r, 'text')! } : null;
    case 'duplicateValues': return { ...base, kind: 'dup' };
    case 'top10': return yes(r, 'percent') ? null : { ...base, kind: yes(r, 'bottom') ? 'bottom' : 'top', a: attr(r, 'rank') ?? '10' };
    case 'colorScale': {
      const s = kid(r, 'colorScale'), v = kids(s, 'cfvo'), cs = kids(s, 'color').map(color), t = v.map((x) => attr(x, 'type')).join();
      return cs.every(Boolean) && (t === 'min,max' || (t === 'min,percentile,max' && num(v[1], 'val') === 50)) ? { ...base, kind: 'scale', colors: cs as string[] } : null;
    }
    case 'dataBar': { const b = kid(r, 'dataBar'), c = color(kid(b, 'color')); return c && kids(b, 'cfvo').map((x) => attr(x, 'type')).join() === 'min,max' ? { ...base, kind: 'bar', colors: [c] } : null; }
  }
  return null;
}
const x14 = (x: Element, name: string) => { const e = kid(x, 'extLst'); return e ? all(e, name) : []; };

export function readExtras(pkg: Pkg, part: string, x: Element, s: Sheet, color: (e: Element | null) => string | undefined, dxfs: CellStyle[], text: (e: Element) => string) {
  const view = kids(kid(x, 'sheetViews'), 'sheetView')[0], pane = kid(view, 'pane');
  if (/^frozen/.test(attr(pane, 'state') ?? '')) {
    const from = parseA1(attr(view, 'topLeftCell') ?? '') ?? { r: 0, c: 0 }, r = num(pane, 'ySplit') ?? 0, c = num(pane, 'xSplit') ?? 0;
    if (r || c) s.freeze = { r: r && r + from.r, c: c && c + from.c };
  }
  const af = kid(x, 'autoFilter'), q = parseRange(attr(af, 'ref') ?? '');
  if (q) {
    const cols: Record<number, string[]> = {}, list = kids(af, 'filterColumn');
    for (const c of list) { const l = kid(c, 'filters'); if (l && !kid(l, 'dateGroupItem')) cols[q.c1 + (num(c, 'colId') ?? 0)] = [...kids(l, 'filter').map((e) => attr(e, 'val') ?? ''), ...(yes(l, 'blank') ? [''] : [])]; }
    s.filter = { ...q, cols };
    // The filter itself works out which rows to hide; other kinds of filter leave their rows hidden.
    if (Object.keys(cols).length === list.length) for (let r = q.r1 + 1; r <= q.r2; r++) if (s.rowH[r] === 0) delete s.rowH[r];
  }
  const rules = kids(x, 'conditionalFormatting').flatMap((e) => kids(e, 'cfRule').map((r) => ({ p: num(r, 'priority') ?? 0, k: readRule(r, ranges(attr(e, 'sqref')), color, dxfs) }))).filter((r) => r.k?.at.length).sort((a, b) => a.p - b.p);
  if (rules.length) s.conds = rules.map((r) => r.k!);
  const valids = [...kids(kid(x, 'dataValidations'), 'dataValidation'), ...x14(x, 'dataValidation')].flatMap((v): Valid[] => {
    const kind = VALID[attr(v, 'type') ?? ''], at = ranges(attr(v, 'sqref') ?? kid(v, 'sqref')?.textContent), a = kid(v, 'formula1')?.textContent, b = kid(v, 'formula2')?.textContent;
    return kind && at.length && a ? [{ at, kind, op: kind === 'list' ? '=' : CMP[attr(v, 'operator') ?? 'between'] ?? 'between', a, ...(b ? { b } : {}), ...(attr(v, 'error') ? { message: attr(v, 'error')! } : {}) }] : [];
  });
  if (valids.length) s.valids = valids;
  for (const c of all(pkg.xml(pkg.rel(part, 'comments')) ?? parseXml('<x/>'), 'comment')) {
    const at = parseA1(attr(c, 'ref') ?? ''), t = kid(c, 'text');
    // Newer comments leave a notice for older programs in front of the words.
    if (at && t) { const row = (s.rows[at.r] ??= {}); row[at.c] = { ...row[at.c], n: text(t).replace(/^\[Threaded comment\][\s\S]*?\nComment:\s*/, '').replace(/\r\n?/g, '\n').trim() }; }
  }
  s.was = snapshot(s);
}
export const notesOf = (s: Sheet) => Object.entries(s.rows).flatMap(([r, row]) => Object.entries(row).filter(([, c]) => c.n).map(([c, x]) => ({ r: +r, c: +c, n: x.n! })));
const snapshot = (s: Sheet) => { const j = (v: unknown) => JSON.stringify(v ?? null); return { freeze: j(s.freeze), filter: j(s.filter), conds: j(s.conds), valids: j(s.valids), notes: j(notesOf(s)) }; };

export function writeExtras(pkg: Pkg, part: string, x: Element, s: Sheet, dxf: (st: CellStyle) => number) {
  const now = snapshot(s), was = s.part ? s.was : undefined, same = (k: keyof typeof now) => (was ? was[k] === now[k] : now[k] === 'null' || now[k] === '[]');
  if (!same('freeze')) {
    let view = kids(kid(x, 'sheetViews'), 'sheetView')[0];
    if (!view) view = kid(put(x, `<sheetViews xmlns="${NS}"><sheetView workbookViewId="0"/></sheetViews>`), 'sheetView')!;
    for (const k of kids(view)) if (k.localName === 'pane' || k.localName === 'selection') k.remove();
    view.removeAttribute('topLeftCell');
    const f = s.freeze;
    if (f && (f.r || f.c)) {
      const p = f.r && f.c ? 'bottomRight' : f.r ? 'bottomLeft' : 'topRight';
      for (const e of kids(parseXml(`<x xmlns="${NS}"><pane${f.c ? ` xSplit="${f.c}"` : ''}${f.r ? ` ySplit="${f.r}"` : ''} topLeftCell="${a1(f.r, f.c)}" activePane="${p}" state="frozen"/><selection pane="${p}"/></x>`).documentElement).reverse()) view.insertBefore(x.ownerDocument.importNode(e, true), view.firstChild);
    }
  }
  if (!same('filter')) {
    kid(x, 'autoFilter')?.remove();
    const f = s.filter;
    if (f) put(x, `<autoFilter xmlns="${NS}" ref="${a1(f.r1, f.c1)}:${a1(f.r2, f.c2)}">${Object.entries(f.cols).map(([c, v]) => `<filterColumn colId="${+c - f.c1}"><filters${v.includes('') ? ' blank="1"' : ''}>${v.filter(Boolean).map((t) => `<filter val="${esc(t)}"/>`).join('')}</filters></filterColumn>`).join('')}</autoFilter>`);
  }
  if (!same('conds')) {
    // Replace the rules we understand. Others, such as icon sets, stay.
    const gone = new Set<string>();
    let p = 0;
    for (const e of kids(x, 'conditionalFormatting')) {
      for (const r of kids(e, 'cfRule')) if (readRule(r, [], () => '#000000', [])) { const id = all(r, 'id')[0]?.textContent; if (id) gone.add(id); r.remove(); } else p = Math.max(p, num(r, 'priority') ?? 0);
      if (!kids(e, 'cfRule').length) e.remove();
    }
    for (const r of x14(x, 'cfRule')) if (gone.has(attr(r, 'id') ?? '')) { const e = r.parentElement!; e.remove(); }
    for (const k of s.conds ?? []) {
      const st = k.style && Object.keys(k.style).length ? ` dxfId="${dxf(k.style)}"` : '', f = (t?: string) => (t == null ? '' : `<formula>${esc(t)}</formula>`), c = (h: string) => `<color rgb="FF${h.slice(1).toUpperCase()}"/>`, at = a1(Math.min(...k.at.map((q) => q.r1)), Math.min(...k.at.map((q) => q.c1)));
      const rule = (type: string, more = '', inner = '') => `<cfRule type="${type}"${st} priority="${++p}"${k.stop ? ' stopIfTrue="1"' : ''}${more}>${inner}</cfRule>`;
      const xml = k.kind === 'cell' ? rule('cellIs', ` operator="${CMP_OUT[k.op ?? '>']}"`, f(k.a) + f(k.b)) : k.kind === 'formula' ? rule('expression', '', f(k.a)) : k.kind === 'text' ? rule('containsText', ` operator="containsText" text="${esc(k.a)}"`, f(`NOT(ISERROR(SEARCH("${(k.a ?? '').replace(/"/g, '""')}",${at})))`))
        : k.kind === 'dup' ? rule('duplicateValues') : k.kind === 'bar' ? rule('dataBar', '', `<dataBar><cfvo type="min"/><cfvo type="max"/>${c(k.colors?.[0] ?? '#638ec6')}</dataBar>`)
        : k.kind === 'scale' ? rule('colorScale', '', `<colorScale><cfvo type="min"/>${k.colors!.length > 2 ? '<cfvo type="percentile" val="50"/>' : ''}<cfvo type="max"/>${k.colors!.map(c).join('')}</colorScale>`) : rule('top10', `${k.kind === 'bottom' ? ' bottom="1"' : ''} rank="${Math.min(1000, Math.max(1, Math.round(+(k.a ?? 10)) || 10))}"`);
      put(x, `<conditionalFormatting xmlns="${NS}" sqref="${sqref(k.at)}">${xml}</conditionalFormatting>`);
    }
  }
  if (!same('valids')) {
    let box = kid(x, 'dataValidations');
    for (const v of kids(box)) if (VALID[attr(v, 'type') ?? '']) v.remove();
    for (const v of x14(x, 'dataValidation')) if (VALID[attr(v, 'type') ?? '']) { const l = v.parentElement!; v.remove(); if (kids(l).length) l.setAttribute('count', String(kids(l).length)); else l.parentElement!.remove(); }
    if (s.valids?.length && !box) box = put(x, `<dataValidations xmlns="${NS}"/>`);
    for (const v of s.valids ?? []) {
      const type = Object.keys(VALID).find((k) => VALID[k] === v.kind)!;
      box!.appendChild(x.ownerDocument.importNode(parseXml(`<dataValidation xmlns="${NS}" type="${type}"${v.kind === 'list' ? '' : ` operator="${CMP_OUT[v.op]}"`} allowBlank="1" showInputMessage="1" showErrorMessage="1"${v.message ? ` error="${esc(v.message.slice(0, 255))}"` : ''} sqref="${sqref(v.at)}"><formula1>${esc(v.kind === 'list' && v.a[0] === '"' ? `"${operandText(v.a).split(',').map((t) => t.trim()).join(',').replace(/"/g, '""')}"` : v.a)}</formula1>${v.b != null ? `<formula2>${esc(v.b)}</formula2>` : ''}</dataValidation>`).documentElement, true));
    }
    const n = kids(box).length;
    if (n) box!.setAttribute('count', String(n)); else box?.remove();
  }
  const ext = kid(x, 'extLst');
  if (ext && (!same('conds') || !same('valids'))) { for (const e of kids(ext)) if (!e.firstElementChild || (/^(conditionalFormattings|dataValidations)$/.test(e.firstElementChild.localName) && !e.firstElementChild.firstElementChild)) e.remove(); if (!kids(ext).length) ext.remove(); }
  if (!same('notes')) writeNotes(pkg, part, x, s);
}

/** Excel needs every note twice: its words, and an old-style drawing of its box. */
function writeNotes(pkg: Pkg, part: string, x: Element, s: Sheet) {
  const notes = notesOf(s), rels = pkg.rels(part);
  for (const r of rels) if (r.type === 'threadedComment') { pkg.removeRel(part, r.id); pkg.delete(r.target); }
  const oldPart = pkg.rel(part, 'comments'), old = oldPart ? pkg.xml(oldPart) : undefined, words = (e: Element) => all(e, 't').map((t) => t.textContent).join('').trim();
  const have = new Map(all(old ?? parseXml('<x/>'), 'comment').map((c) => [attr(c, 'ref') + '\n' + words(c), c]));
  const authors = old ? kids(kid(old.documentElement, 'authors')).map(toXml).join('') || '<author/>' : '<author/>';
  const legacy = kid(x, 'legacyDrawing'), vmlPart = legacy ? rels.find((r) => r.id === legacy.getAttributeNS(RNS, 'id'))?.target : undefined;
  // Boxes of notes are drawn anew; buttons and other form controls in the same part stay.
  const kept = (vmlPart ? pkg.text(vmlPart) ?? '' : '').match(/<v:shape\b[\s\S]*?<\/v:shape>/g)?.filter((v) => !/ObjectType="Note"/.test(v)) ?? [];
  if (!notes.length && !kept.length) {
    legacy?.remove();
    for (const r of rels) if (r.type === 'comments' || r.target === vmlPart) { pkg.removeRel(part, r.id); pkg.delete(r.target); }
    return;
  }
  const cp = oldPart ?? pkg.free('xl/comments', '.xml'), vp = vmlPart ?? pkg.free('xl/drawings/vmlDrawing', '.vml');
  pkg.set(cp, `${XML_HEAD}<comments xmlns="${NS}"><authors>${authors}</authors><commentList>${notes.map((n) => { const o = have.get(a1(n.r, n.c) + '\n' + n.n); return o ? toXml(o) : `<comment ref="${a1(n.r, n.c)}" authorId="0"><text><r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">${esc(n.n)}</t></r></text></comment>`; }).join('')}</commentList></comments>`);
  const box = (n: { r: number; c: number; n: string }, i: number) => `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:1.5pt;width:144pt;height:79pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${n.c + 1}, 15, ${Math.max(0, n.r - 1)}, 10, ${n.c + 3}, 15, ${Math.max(0, n.r - 1) + Math.max(4, Math.min(20, Math.ceil(n.n.length / 24) + n.n.split('\n').length))}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${n.r}</x:Row><x:Column>${n.c}</x:Column></x:ClientData></v:shape>`;
  const types = (vmlPart ? pkg.text(vmlPart) ?? '' : '').match(/<v:shapetype\b[\s\S]*?<\/v:shapetype>/g)?.filter((t) => !t.includes('_x0000_t202')) ?? [];
  pkg.set(vp, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${types.join('')}${kept.join('')}${notes.map((n, i) => box(n, i + 500 * +!!kept.length)).join('')}</xml>`);
  if (!oldPart) { pkg.addRel(part, 'comments', cp); pkg.addType(cp, CT + 'spreadsheetml.comments+xml'); }
  if (!vmlPart) {
    pkg.addExt('vml', CT + 'vmlDrawing');
    const e = put(x, `<legacyDrawing xmlns="${NS}"/>`);
    e.setAttributeNS(RNS, 'r:id', pkg.addRel(part, 'vmlDrawing', vp));
  }
}
