/** Frozen panes, filters, colour rules, typing limits, notes and hidden rows in .ods files. */
import { a1, parseA1, shiftFormula, tokenize } from '../sheet/formula';
import { operandText } from '../sheet/rules';
import type { CellStyle, Cond, Merge, Sheet, SheetData, Valid } from '../types';
import type { Odf } from './odf';
import { all, attr, esc, kid, kids, num, parseXml } from './xml';

const REF = /\[\$?('(?:[^']|'')+'|[^.[\]']+)?\.(\$?[A-Z]+\$?\d+)(?::(?:\$?(?:'(?:[^']|'')+'|[^.[\]']+))?\.(\$?[A-Z]+\$?\d+))?\]/g;
/** OpenFormula -> A1-style formula. */
export const fromOf = (s: string) => s.replace(/^of:=?/, '').split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : p.replace(REF, (_m, sh, a, z) => `${sh ? sh + '!' : ''}${a}${z ? ':' + z : ''}`).replace(/;/g, ','))).join('');
/** A1-style formula -> OpenFormula, without the "of:=". */
export function toOf(f: string): string {
  try {
    return tokenize(f).map((t) => {
      if (t.k === 'op' && t.s === ',') return ';';
      if (t.k !== 'ref') return t.s;
      const i = t.s.lastIndexOf('!');
      return `[${t.s.slice(i + 1).split(':').map((x, k) => (k === 0 && i > 0 ? '$' + t.s.slice(0, i) : '') + '.' + x).join(':')}]`;
    }).join('');
  } catch { return f; }
}
export const quoted = (name: string) => (/^[A-Za-z_]\w*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
const addr = (name: string, q: Merge) => `${quoted(name)}.${a1(q.r1, q.c1)}:${quoted(name)}.${a1(q.r2, q.c2)}`;
const area = (s: string | null): Merge | null => { const [a, b] = (s ?? '').match(/\.\$?[A-Z]+\$?\d+/g)?.map((x) => parseA1(x.slice(1))!) ?? []; return a ? { r1: a.r, c1: a.c, r2: (b ?? a).r, c2: (b ?? a).c } : null; };
const args = (s: string) => { const out = ['']; let d = 0, q = false; for (const ch of s) { if (ch === '"') q = !q; if (!q) { if ('([{'.includes(ch)) d++; if (')]}'.includes(ch)) d--; } if (!q && !d && (ch === ',' || ch === ';')) out.push(''); else out[out.length - 1] += ch; } return out.map((x) => fromOf(x.trim())); };
const COMPARE = /^(>=|<=|!=|<>|=|<|>)(.+)$/s, op = (s: string) => (s === '!=' ? '<>' : s), opOut = (s: string) => (s === '<>' ? '!=' : s);

function condition(t: string): Pick<Cond, 'kind' | 'op' | 'a' | 'b'> | null {
  const m = COMPARE.exec(t), f = /^([a-z-]+)(?:\((.*)\))?$/s.exec(t);
  if (m) return { kind: 'cell', op: op(m[1]), a: fromOf(m[2]) };
  if (!f) return null;
  const x = f[2] ?? '';
  switch (f[1]) {
    case 'between': case 'not-between': { const [a, b] = args(x); return { kind: 'cell', op: f[1] === 'between' ? 'between' : 'outside', a, b }; }
    case 'formula-is': return { kind: 'formula', a: fromOf(x) };
    case 'contains-text': return { kind: 'text', a: operandText(fromOf(x)).replace(/^=/, '') };
    case 'duplicate': return { kind: 'dup' };
    case 'top-elements': return { kind: 'top', a: x };
    case 'bottom-elements': return { kind: 'bottom', a: x };
  }
  return null;
}
function limit(t: string): Pick<Valid, 'kind' | 'op' | 'a' | 'b'> | null {
  t = t.replace(/^of:/, '');
  let m = /^cell-content-is-in-list\((.*)\)$/s.exec(t);
  if (m) { const l = args(m[1]); return { kind: 'list', op: '=', a: l.length > 1 || l[0][0] === '"' ? `"${l.map((x) => operandText(x).replace(/"/g, '""')).join(',')}"` : l[0] }; }
  m = /^cell-content-text-length(?:\(\)(.*)|-is-(not-)?between\((.*)\))$/s.exec(t);
  const kind = m ? 'length' : /^cell-content-is-(whole|decimal|date)/.exec(t)?.[1] as Valid['kind'] | undefined;
  if (!kind) return null;
  const rest = m ? m[1] ?? '' : t.replace(/^[a-z-]+\(\)\s*and\s*/, '').replace(/^cell-content\(\)/, ''), b = m ? [m[2], m[3]] : /^cell-content-is-(not-)?between\((.*)\)$/s.exec(rest)?.slice(1), c = COMPARE.exec(rest);
  if (b?.[1]) { const [x, y] = args(b[1]); return { kind, op: b[0] ? 'outside' : 'between', a: x, b: y }; }
  return c ? { kind, op: op(c[1]), a: fromOf(c[2]) } : null;
}
export interface Lost { conds?: boolean; valids?: boolean }

export function readOdsExtras(o: Odf, data: SheetData, tables: Element[], look: (n: string | null) => CellStyle): Lost {
  const lost: Lost = {}, limits = new Map<string, Omit<Valid, 'at'>>(), hex6 = (s: string | null) => (/^#[0-9a-f]{6}$/i.test(s ?? '') ? s!.toLowerCase() : null);
  for (const v of all(o.content, 'content-validation')) {
    const l = limit(attr(v, 'condition') ?? ''), message = kids(kid(v, 'error-message'), 'p').map((p) => p.textContent).join('\n');
    if (l) limits.set(attr(v, 'name') ?? '', { ...l, ...(message ? { message } : {}) }); else if (attr(v, 'condition')) lost.valids = true;
  }
  const flat = (e: Element, name: string): Element[] => kids(e).flatMap((c) => (c.localName === name ? [c] : /-(group|rows|columns)$/.test(c.localName) ? flat(c, name) : []));
  tables.forEach((t, si) => {
    const s = data.sheets[si];
    if (!s) return;
    let ri = 0, ci = 0;
    for (const c of flat(t, 'table-column')) { const n = num(c, 'number-columns-repeated') ?? 1; if (attr(c, 'visibility') === 'collapse' && n < 1000) for (let i = 0; i < n; i++) s.colW[ci + i] = 0; ci += n; }
    const spots = new Map<string, Merge[]>();
    for (const r of flat(t, 'table-row')) {
      const n = num(r, 'number-rows-repeated') ?? 1;
      if (attr(r, 'visibility') === 'collapse' && n < 5000) for (let i = 0; i < n; i++) s.rowH[ri + i] = 0;
      let c = 0;
      for (const e of kids(r)) {
        const rep = num(e, 'number-columns-repeated') ?? 1, vn = attr(e, 'content-validation-name'), note = kid(e, 'annotation');
        if (vn && limits.has(vn)) { const l = spots.get(vn) ?? [], up = l.find((q) => q.r2 === ri - 1 && q.c1 === c && q.c2 === c + rep - 1); if (up) up.r2 += n; else l.push({ r1: ri, c1: c, r2: ri + n - 1, c2: c + rep - 1 }); spots.set(vn, l); }
        if (note) { const w = kids(note).filter((p) => p.localName === 'p' || p.localName === 'list').map((p) => p.textContent).join('\n'), row = (s.rows[ri] ??= {}); if (w) row[c] = { ...row[c], n: w }; }
        c += rep;
      }
      ri += n;
    }
    if (spots.size) s.valids = [...spots].map(([k, at]) => ({ at, ...limits.get(k)! }));
    const conds: Cond[] = [];
    for (const f of all(t, 'conditional-format')) {
      const at = (attr(f, 'target-range-address') ?? '').match(/(?:'(?:[^']|'')+'|[^\s'])+/g)?.map(area).filter((q): q is Merge => !!q) ?? [];
      if (!at.length) continue;
      const top = { r: Math.min(...at.map((q) => q.r1)), c: Math.min(...at.map((q) => q.c1)) };
      for (const e of kids(f)) {
        const cs = kids(e, 'color-scale-entry').map((x) => hex6(attr(x, 'color'))), types = kids(e, 'color-scale-entry').map((x) => attr(x, 'type')).join();
        const k = e.localName === 'condition' ? condition((attr(e, 'value') ?? '').trim()) : null, bar = hex6(attr(e, 'positive-color'));
        if (k) {
          const { font: _f, size: _s, ...style } = look(attr(e, 'apply-style-name')), from = area('.' + (attr(e, 'base-cell-address') ?? '').split('.').pop()) ?? { r1: top.r, c1: top.c };
          const own = (x?: string) => (x == null || k.kind === 'text' || k.kind === 'top' || k.kind === 'bottom' ? x : shiftFormula(x, top.r - from.r1, top.c - from.c1));
          conds.push({ at, ...k, ...(k.a != null ? { a: own(k.a) } : {}), ...(k.b != null ? { b: own(k.b) } : {}), style });
        } else if (e.localName === 'color-scale' && cs.length > 1 && cs.length < 4 && cs.every(Boolean) && /^minimum,(percentile,)?maximum$/.test(types)) conds.push({ at, kind: 'scale', colors: cs as string[] });
        else if (e.localName === 'data-bar' && bar) conds.push({ at, kind: 'bar', colors: [bar] });
        else lost.conds = true;
      }
    }
    if (conds.length) s.conds = conds;
  });
  for (const d of all(o.content, 'database-range')) {
    const target = attr(d, 'target-range-address'), q = attr(d, 'display-filter-buttons') === 'true' ? area(target) : null;
    const s = q && data.sheets.find((x) => target!.replace(/^\$/, '').startsWith(quoted(x.name) + '.') || target!.replace(/^\$/, '').startsWith(`'${x.name}'.`));
    if (!s) continue;
    const cols: Record<number, string[]> = {};
    for (const c of all(d, 'filter-condition')) if (attr(c, 'operator') === '=' || attr(c, 'operator') === 'empty') { const items = kids(c, 'filter-set-item'); cols[q.c1 + (num(c, 'field-number') ?? 0)] = attr(c, 'operator') === 'empty' ? [''] : items.length ? items.map((x) => attr(x, 'value') ?? '') : [attr(c, 'value') ?? '']; }
    s.filter = { ...q, cols };
  }
  // Frozen rows and columns are part of the view, kept with the window settings.
  const set = o.pkg ? o.pkg.xml('settings.xml') : o.content;
  for (const e of all(set ?? parseXml('<x/>'), 'config-item-map-entry')) {
    const s = data.sheets.find((x) => x.name === attr(e, 'name')), g = (n: string) => +(kids(e, 'config-item').find((i) => attr(i, 'name') === n)?.textContent ?? 0) || 0;
    if (s && attr(e.parentElement, 'name') === 'Tables') { const f = { r: g('VerticalSplitMode') === 2 ? g('VerticalSplitPosition') : 0, c: g('HorizontalSplitMode') === 2 ? g('HorizontalSplitPosition') : 0 }; if (f.r || f.c) s.freeze = f; }
  }
  return lost;
}

export function odsConds(s: Sheet, style: (c: CellStyle) => string): string {
  if (!s.conds?.length) return '';
  return `<calcext:conditional-formats>${s.conds.map((k) => {
    const base = `${quoted(s.name)}.${a1(Math.min(...k.at.map((q) => q.r1)), Math.min(...k.at.map((q) => q.c1)))}`, a = toOf(k.a ?? ''), b = toOf(k.b ?? '');
    const v = k.kind === 'cell' ? (k.op === 'between' ? `between(${a},${b})` : k.op === 'outside' ? `not-between(${a},${b})` : opOut(k.op ?? '>') + a) : k.kind === 'formula' ? `formula-is(${a})` : k.kind === 'text' ? `contains-text("${(k.a ?? '').replace(/"/g, '""')}")` : k.kind === 'dup' ? 'duplicate' : `${k.kind}-elements(${k.a ?? 10})`;
    const cs = k.colors ?? [], entry = (type: string, color: string, val = 0) => `<calcext:color-scale-entry calcext:value="${val}" calcext:type="${type}" calcext:color="${color}"/>`;
    const inner = k.kind === 'scale' ? `<calcext:color-scale>${entry('minimum', cs[0])}${cs.length > 2 ? entry('percentile', cs[1], 50) : ''}${entry('maximum', cs[cs.length - 1])}</calcext:color-scale>`
      : k.kind === 'bar' ? `<calcext:data-bar calcext:max-length="100" calcext:gradient="false" calcext:negative-color="#ff0000" calcext:positive-color="${cs[0]}" calcext:axis-color="#000000"><calcext:formatting-entry calcext:value="0" calcext:type="auto-minimum"/><calcext:formatting-entry calcext:value="0" calcext:type="auto-maximum"/></calcext:data-bar>`
      : `<calcext:condition calcext:apply-style-name="${style(k.style ?? {})}" calcext:value="${esc(v)}" calcext:base-cell-address="${esc(base)}"/>`;
    return `<calcext:conditional-format calcext:target-range-address="${esc(k.at.map((q) => addr(s.name, q)).join(' '))}">${inner}</calcext:conditional-format>`;
  }).join('')}</calcext:conditional-formats>`;
}
export const odsValids = (b: SheetData) => {
  const xml = b.sheets.flatMap((s, si) => (s.valids ?? []).map((v, i) => {
    const a = toOf(v.a), z = toOf(v.b ?? ''), cmp = (what: string, plain: string) => (v.op === 'between' ? `${what}-is-between(${a},${z})` : v.op === 'outside' ? `${what}-is-not-between(${a},${z})` : `${plain}${opOut(v.op)}${a}`);
    const c = v.kind === 'list' ? `cell-content-is-in-list(${v.a[0] === '"' ? operandText(v.a).split(',').map((x) => `"${x.trim().replace(/"/g, '""')}"`).join(';') : a})` : v.kind === 'length' ? cmp('cell-content-text-length', 'cell-content-text-length()') : `cell-content-is-${v.kind === 'whole' ? 'whole-number' : v.kind === 'decimal' ? 'decimal-number' : 'date'}() and ${cmp('cell-content', 'cell-content()')}`;
    return `<table:content-validation table:name="val${si}_${i}" table:condition="${esc('of:' + c)}" table:allow-empty-cell="true" table:base-cell-address="${esc(`${quoted(s.name)}.${a1(v.at[0].r1, v.at[0].c1)}`)}"><table:error-message table:message-type="stop" table:display="true">${(v.message ?? '').split('\n').filter(Boolean).map((l) => `<text:p>${esc(l)}</text:p>`).join('')}</table:error-message></table:content-validation>`;
  })).join('');
  return xml && `<table:content-validations>${xml}</table:content-validations>`;
};
export const odsFilters = (b: SheetData) => {
  const xml = b.sheets.map((s, i) => {
    const f = s.filter;
    if (!f) return '';
    const on = Object.entries(f.cols).map(([c, v]) => (v.length === 1 && !v[0] ? `<table:filter-condition table:field-number="${+c - f.c1}" table:value="" table:operator="empty"/>` : `<table:filter-condition table:field-number="${+c - f.c1}" table:value="${esc(v[0] ?? '')}" table:operator="=">${v.map((x) => `<table:filter-set-item table:value="${esc(x)}"/>`).join('')}</table:filter-condition>`));
    return `<table:database-range table:name="__Anonymous_Sheet_DB__${i}" table:target-range-address="${esc(addr(s.name, f))}" table:display-filter-buttons="true">${on.length ? `<table:filter>${on.length > 1 ? `<table:filter-and>${on.join('')}</table:filter-and>` : on[0]}</table:filter>` : ''}</table:database-range>`;
  }).join('');
  return xml && `<table:database-ranges>${xml}</table:database-ranges>`;
};
/** Contents of settings.xml: only the frozen panes. */
export function odsSettings(b: SheetData): string {
  if (!b.sheets.some((s) => s.freeze)) return '';
  const item = (n: string, type: string, v: number | string) => `<config:config-item config:name="${n}" config:type="${type}">${v}</config:config-item>`;
  return `<office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>${item('ViewId', 'string', 'view1')}${item('ActiveTable', 'string', esc((b.sheets.find((s) => !s.hidden) ?? b.sheets[0]).name))}<config:config-item-map-named config:name="Tables">${b.sheets.map((s) => { const f = s.freeze ?? { r: 0, c: 0 }; return `<config:config-item-map-entry config:name="${esc(s.name)}">${item('CursorPositionX', 'int', 0)}${item('CursorPositionY', 'int', 0)}${item('HorizontalSplitMode', 'short', f.c ? 2 : 0)}${item('VerticalSplitMode', 'short', f.r ? 2 : 0)}${item('HorizontalSplitPosition', 'int', f.c)}${item('VerticalSplitPosition', 'int', f.r)}${item('ActiveSplitRange', 'short', f.r && f.c ? 3 : f.c ? 1 : 2)}${item('PositionLeft', 'int', 0)}${item('PositionRight', 'int', f.c)}${item('PositionTop', 'int', 0)}${item('PositionBottom', 'int', f.r)}</config:config-item-map-entry>`; }).join('')}</config:config-item-map-named></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings>`;
}
