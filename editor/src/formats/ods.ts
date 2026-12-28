import { resolveChart } from '../chart/model';
import { uid, type Border, type CellStyle, type SheetChart, type SheetData } from '../types';
import { Calc, FErr, format, isDateFmt } from '../sheet/formula';
import { filteredOut, inside } from '../sheet/rules';
import { odsConds, odsFilters, odsSettings, odsValids, readOdsExtras, toOf } from './ods-extras';
import { DEF_H, DEF_W, styleIndex, used } from '../sheet/ops';
import { AutoStyles, len, Odf, odfZip, spaces, textProps } from './odf';
import { hex } from './rich';
import { all, attr, esc, kid, kids, num, round } from './xml';
import { readOther } from './xlsx';

/** SheetJS supplies values, formulas and number formats; this adds the look of the cells. */
export async function readOds(bytes: Uint8Array, ext: string): Promise<{ data: SheetData; lossy: string[] }> {
  const o = await Odf.open(bytes);
  let data = readOther(bytes, ext).data;
  // "0" is how a General style comes back when it doesn't name its decimals.
  const plain = [o.content, o.styleDoc].some((d) => d && all(d, 'number-style').some((n) => { const x = kid(n, 'number'); return x && attr(x, 'decimal-places') == null && attr(x, 'min-integer-digits') === '1'; }));
  if (plain) data = { ...data, styles: data.styles.map((s) => (s.nf === '0' ? {} : s)) };
  const ref = /\[\$?('(?:[^']|'')+'|[^.[\]']+)?\.(\$?[A-Z]+\$?\d+)(?::(?:\$?(?:'(?:[^']|'')+'|[^.[\]']+))?\.(\$?[A-Z]+\$?\d+))?\]/g;
  for (const s of data.sheets) for (const r in s.rows) for (const c in s.rows[r]) { const x = s.rows[r][c]; if (x.f?.includes('[')) x.f = x.f.replace(ref, (_m, sh, a, z) => `${sh ? sh + '!' : ''}${a}${z ? ':' + z : ''}`); }
  const memo = new Map<string, CellStyle>();
  const look = (name: string | null): CellStyle => {
    const key = name ?? '';
    let s = memo.get(key);
    if (s) return s;
    const ch = o.chain('table-cell', name), r = o.run(ch, {});
    s = {};
    if (r.b) s.b = true; if (r.i) s.i = true; if (r.u) s.u = true; if (r.s) s.s = true;
    if (r.color && r.color !== '#000000') s.color = r.color;
    if (r.font && !/^(Liberation Sans|Arial)$/.test(r.font)) s.font = r.font;
    if (r.size && r.size !== 10) s.size = r.size;
    for (const e of ch) {
      const c = kid(e, 'table-cell-properties'), p = kid(e, 'paragraph-properties');
      const bg = attr(c, 'background-color');
      if (bg) s.bg = hex(bg);
      if (attr(c, 'wrap-option')) s.wrap = attr(c, 'wrap-option') === 'wrap' || undefined;
      const va = attr(c, 'vertical-align');
      if (va) s.valign = va === 'middle' ? 'middle' : va === 'top' ? 'top' : undefined;
      const ta = attr(p, 'text-align');
      if (ta) s.align = ta === 'center' ? 'center' : ta === 'end' ? 'right' : ta === 'start' && attr(c, 'text-align-source') !== 'value-type' ? 'left' : undefined;
      for (const [k, n] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']] as const) {
        const b = attr(c, 'border-' + n) ?? c?.getAttribute('fo:border');
        const m = /([\d.]+\w+)\s+(\w+)\s+(#\w+)/.exec(b ?? '');
        if (m) s.border = { ...s.border, [k]: { w: m[2] === 'double' ? 'double' : m[2] === 'dashed' ? 'dashed' : m[2] === 'dotted' ? 'dotted' : (len(m[1]) ?? 1) > 2 ? 'thick' : (len(m[1]) ?? 1) > 1.2 ? 'medium' : 'thin', c: hex(m[3])! } as Border };
      }
    }
    memo.set(key, s);
    return s;
  };
  const tables = all(o.content, 'table').filter((t) => t.parentElement?.localName === 'spreadsheet');
  tables.forEach((t, si) => {
    const sheet = data.sheets[si];
    if (!sheet) return;
    const rows = { ...sheet.rows }, colDef: (string | null)[] = [];
    const flat = (e: Element, name: string): Element[] => kids(e).flatMap((c) => (c.localName === name ? [c] : /-(group|rows|columns)$/.test(c.localName) ? flat(c, name) : []));
    let ci = 0;
    for (const c of flat(t, 'table-column')) {
      const n = Math.min(num(c, 'number-columns-repeated') ?? 1, 1024), w = len(attr(kid(o.styles.get(`table-column:${attr(c, 'style-name')}`), 'table-column-properties'), 'column-width'));
      for (let i = 0; i < n && ci < 1024; i++, ci++) { colDef[ci] = attr(c, 'default-cell-style-name'); if (w && n < 50 && ci < 200) sheet.colW[ci] = Math.round(w / 0.75); }
    }
    let ri = 0;
    for (const r of flat(t, 'table-row')) {
      const n = num(r, 'number-rows-repeated') ?? 1;
      if (n < 1000) for (let k = 0; k < n; k++, ri++) {
        const rs = kid(o.styles.get(`table-row:${attr(r, 'style-name')}`), 'table-row-properties'), h = len(attr(rs, 'row-height'));
        if (h && attr(rs, 'use-optimal-row-height') === 'false') sheet.rowH[ri] = Math.round(h / 0.75);
        let c = 0;
        for (const e of kids(r)) {
          const rep = num(e, 'number-columns-repeated') ?? 1;
          if (e.localName.endsWith('table-cell') && rep < 500) for (let j = 0; j < rep; j++) {
            const old = rows[ri]?.[c + j], sn = attr(e, 'style-name') ?? attr(r, 'default-cell-style-name') ?? colDef[c + j];
            const st = look(sn);
            if (Object.keys(st).length && (attr(e, 'style-name') || old)) {
              let i: number;
              [data, i] = styleIndex(data, { ...data.styles[old?.s ?? 0], ...st });
              rows[ri] = { ...rows[ri], [c + j]: { ...old, s: i } };
            }
          }
          c += rep;
        }
      } else ri += n;
    }
    data = { ...data, sheets: data.sheets.map((s, i) => (i === si ? { ...sheet, rows } : s)) };
  });
  // Charts sit either on the sheet itself or inside the cell they are anchored to.
  tables.forEach((t, si) => {
    const s = data.sheets[si], charts: SheetChart[] = [];
    if (!s) return;
    const sum = (n: number, sizes: Record<number, number>, def: number) => { let p = 0; for (let i = 0; i < n; i++) p += sizes[i] ?? def; return p; };
    for (const f of all(t, 'frame')) {
      const chart = o.chart(f, true);
      if (!chart) continue;
      const cell = f.parentElement!.localName.endsWith('table-cell') ? f.parentElement! : null;
      let x = (len(attr(f, 'x')) ?? 0) / 0.75, y = (len(attr(f, 'y')) ?? 0) / 0.75;
      if (cell) {
        let c = 0, r = 0;
        for (let p = cell.previousElementSibling; p; p = p.previousElementSibling) c += num(p, 'number-columns-repeated') ?? 1;
        for (let p = cell.parentElement!.previousElementSibling; p; p = p.previousElementSibling) if (p.localName === 'table-row') r += num(p, 'number-rows-repeated') ?? 1;
        x += sum(Math.min(c, 5000), s.colW, DEF_W); y += sum(Math.min(r, 50000), s.rowH, DEF_H);
      }
      charts.push({ id: uid(), x: Math.round(x), y: Math.round(y), w: Math.round((len(attr(f, 'width')) ?? 360) / 0.75), h: Math.round((len(attr(f, 'height')) ?? 216) / 0.75), chart });
    }
    if (charts.length) data = { ...data, sheets: data.sheets.map((q, i) => (i === si ? { ...q, charts } : q)) };
  });
  const lossy: string[] = [], lost = readOdsExtras(o, data, tables, look);
  if (all(o.content, 'object').some((e) => !o.chart(e.parentElement!, true))) lossy.push('some charts and embedded objects');
  if (all(o.content, 'image').length) lossy.push('pictures');
  if (lost.valids) lossy.push('some data validation');
  if (lost.conds) lossy.push('some conditional formatting');
  if (all(o.content, 'data-pilot-table').length) lossy.push('pivot tables');
  return { data, lossy };
}

const DATE_TOK: Record<string, string> = { yyyy: '<number:year number:style="long"/>', yy: '<number:year/>', mmmm: '<number:month number:style="long" number:textual="true"/>', mmm: '<number:month number:textual="true"/>', mm: '<number:month number:style="long"/>', m: '<number:month/>', dddd: '<number:day-of-week number:style="long"/>', ddd: '<number:day-of-week/>', dd: '<number:day number:style="long"/>', d: '<number:day/>', hh: '<number:hours number:style="long"/>', h: '<number:hours/>', MM: '<number:minutes number:style="long"/>', M: '<number:minutes/>', ss: '<number:seconds number:style="long"/>', s: '<number:seconds/>', 'am/pm': '<number:am-pm/>' };
/** Excel number format -> ODF number style. Uses the first section of the code. */
function numStyle(name: string, nf: string): string {
  const code = nf.split(';')[0].replace(/\[[^\]]*\]/g, '').replace(/_./g, ' ').replace(/\*./g, '');
  const txt = (s: string) => (s ? `<number:text>${esc(s)}</number:text>` : '');
  if (isDateFmt(nf)) {
    let time = false;
    const parts = [...code.matchAll(/"([^"]*)"|\\(.)|(am\/pm)|(y+|m+|d+|h+|s+)|([^"\\])/gi)].map((m) => {
      if (m[3]) return DATE_TOK['am/pm'];
      if (!m[4]) return txt(m[1] ?? m[2] ?? m[5]);
      let t = m[4].toLowerCase();
      if (t[0] === 'h') time = true;
      const after = code.slice(m.index! + t.length);
      if (t[0] === 'm' && t.length < 3 && (time || /^[:.]?s/i.test(after))) { time = false; t = t.toUpperCase(); }
      return DATE_TOK[t] ?? DATE_TOK[t[0]] ?? '';
    }).join('');
    const tag = /[yd]/i.test(code.replace(/"[^"]*"/g, '')) ? 'date-style' : 'time-style';
    return `<number:${tag} style:name="${name}">${parts}</number:${tag}>`;
  }
  const m = /[#0?][#0?,]*(?:\.([#0?]+))?(E\+0+)?/.exec(code.replace(/"[^"]*"/g, (q) => ' '.repeat(q.length)));
  if (!m) return `<number:text-style style:name="${name}"><number:text-content/></number:text-style>`;
  const clean = (s: string) => s.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1');
  const pre = clean(code.slice(0, m.index)), post = clean(code.slice(m.index + m[0].length));
  const dec = m[1]?.length ?? 0, n = m[2] ? `<number:scientific-number number:decimal-places="${dec}" number:min-integer-digits="1" number:min-exponent-digits="2"/>` : `<number:number number:decimal-places="${dec}" number:min-decimal-places="${(m[1] ?? '').replace(/[^0]/g, '').length}" number:min-integer-digits="${Math.max(1, (/0+(?=\.|$)/.exec(m[0].replace(/,/g, '').split('.')[0])?.[0] ?? '').length)}"${m[0].includes(',') ? ' number:grouping="true"' : ''}/>`;
  const tag = post.includes('%') ? 'percentage-style' : 'number-style';
  return `<number:${tag} style:name="${name}">${txt(pre)}${n}${txt(post)}</number:${tag}>`;
}

export async function writeOds(b: SheetData, ext = 'ods'): Promise<Uint8Array> {
  const au = new AutoStyles(), calc = new Calc(b), nfs = new Map<string, string>();
  const pt = (px: number) => `${round(px * 0.75)}pt`;
  const named: string[] = [];
  const look = (s: CellStyle): [string, string] => {
    let nn = '';
    if (s.nf && s.nf !== 'General') { if (!nfs.has(s.nf)) nfs.set(s.nf, `N${100 + nfs.size}`); nn = ` style:data-style-name="${nfs.get(s.nf)}"`; }
    const bd = (n: string, x?: Border) => (x ? ` fo:border-${n}="${x.w === 'thick' ? 2.5 : x.w === 'medium' ? 1.75 : x.w === 'double' ? 2.5 : 0.75}pt ${['double', 'dashed', 'dotted'].includes(x.w) ? x.w : 'solid'} ${x.c}"` : '');
    const cp = `${s.bg ? ` fo:background-color="${s.bg}"` : ''}${s.wrap ? ' fo:wrap-option="wrap"' : ''}${s.valign ? ` style:vertical-align="${s.valign}"` : ''}${s.align ? ' style:text-align-source="fix"' : ''}${bd('top', s.border?.t)}${bd('right', s.border?.r)}${bd('bottom', s.border?.b)}${bd('left', s.border?.l)}`;
    const props = (cp ? `<style:table-cell-properties${cp}/>` : '') + (s.align ? `<style:paragraph-properties fo:text-align="${s.align === 'left' ? 'start' : s.align === 'right' ? 'end' : 'center'}"/>` : '')
      + textProps({ b: s.b, i: s.i, u: s.u, s: s.s, color: s.color ?? '#000000', size: s.size ?? 0, font: s.font ?? '' }, { color: '#000000', size: 0, font: '' });
    return [props, nn];
  };
  const cellStyle = b.styles.map((s, i) => { if (!i && !Object.keys(s).length) return ''; const [props, nn] = look(s); return au.get('table-cell', props, 'Default', 'ce', nn); });
  // Colour rules refer to named styles.
  const condStyle = (s: CellStyle) => { const [props, nn] = look(s), n = `Rule_${named.length + 1}`; named.push(`<style:style style:name="${n}" style:family="table-cell" style:parent-style-name="Default"${nn}>${props}</style:style>`); return n; };
  const sheets = b.sheets.map((s, si) => {
    const u = used(s), out = filteredOut(b, calc, si), limit = (r: number, c: number) => { const i = s.valids?.findIndex((v) => v.at.some((q) => inside(q, r, c))) ?? -1; return i < 0 ? '' : ` table:content-validation-name="val${si}_${i}"`; }, limited = (r: number) => Math.max(-1, ...(s.valids ?? []).flatMap((v) => v.at.filter((q) => r >= q.r1 && r <= q.r2).map((q) => Math.min(q.c2, 1023)))), cov = new Set<string>(), span = new Map<string, string>();
    for (const m of s.merges) { span.set(`${m.r1},${m.c1}`, ` table:number-columns-spanned="${m.c2 - m.c1 + 1}" table:number-rows-spanned="${m.r2 - m.r1 + 1}"`); for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r > m.r1 || c > m.c1) cov.add(`${r},${c}`); }
    const maxC = Math.max(u.c, ...Object.keys(s.colW).map(Number), 0);
    let cols = '';
    for (let c = 0; c <= maxC; c++) cols += `<table:table-column table:style-name="${au.get('table-column', `<style:table-column-properties style:column-width="${pt(s.colW[c] || 72)}"/>`, '', 'co')}"${s.colW[c] === 0 ? ' table:visibility="collapse"' : ''}/>`;
    let rows = '', gap = 0;
    const fill = () => { if (gap) rows += `<table:table-row${gap > 1 ? ` table:number-rows-repeated="${gap}"` : ''}><table:table-cell/></table:table-row>`; gap = 0; };
    for (let r = 0; r <= u.r; r++) {
      const row = s.rows[r], h = s.rowH[r];
      const covers = s.merges.some((m) => r >= m.r1 && r <= m.r2);
      if (!row && h == null && !covers && !out.has(r) && limited(r) < 0) { gap++; continue; }
      fill();
      let x = '', skip = 0, held = '';
      const flush = () => { if (skip) x += `<table:table-cell${held}${skip > 1 ? ` table:number-columns-repeated="${skip}"` : ''}/>`; skip = 0; };
      const last = Math.max(covers ? maxC : -1, limited(r), ...Object.keys(row ?? {}).map(Number));
      for (let c = 0; c <= last; c++) {
        const cell = row?.[c], k = `${r},${c}`;
        if (cov.has(k)) { flush(); x += '<table:covered-table-cell/>'; continue; }
        const vn = limit(r, c);
        if (!cell && !span.has(k)) { if (vn !== held) { flush(); held = vn; } skip++; continue; }
        flush();
        const v = cell?.f != null ? calc.get(si, r, c) : cell?.v, st = b.styles[cell?.s ?? 0];
        let a = `${vn}${cellStyle[cell?.s ?? 0] ? ` table:style-name="${cellStyle[cell!.s!]}"` : ''}${span.get(k) ?? ''}${cell?.f != null ? ` table:formula="${esc('of:=' + toOf(cell.f))}"` : ''}`, body = '';
        if (v instanceof FErr) { a += ' office:value-type="string" office:string-value="" calcext:value-type="error"'; body = v.code; }
        else if (typeof v === 'number') {
          if (isDateFmt(st?.nf)) {
            const code = st!.nf!.replace(/"[^"]*"/g, '');
            if (/[yd]/i.test(code)) a += ` office:value-type="date" office:date-value="${format(v, v % 1 ? 'yyyy-mm-dd"T"hh:mm:ss' : 'yyyy-mm-dd').text}"`;
            else { const q = Math.round(v * 86400); a += ` office:value-type="time" office:time-value="PT${Math.floor(q / 3600)}H${Math.floor((q % 3600) / 60)}M${q % 60}S"`; }
          } else a += ` office:value-type="${st?.nf?.includes('%') ? 'percentage' : 'float'}" office:value="${v}"`;
          body = format(v, st?.nf).text;
        } else if (typeof v === 'boolean') { a += ` office:value-type="boolean" office:boolean-value="${v}"`; body = v ? 'TRUE' : 'FALSE'; }
        else if (v != null) { a += ' office:value-type="string"'; body = v; }
        x += `<table:table-cell${a}>${cell?.n ? `<office:annotation office:display="false">${cell.n.split('\n').map((l) => `<text:p>${spaces(l)}</text:p>`).join('')}</office:annotation>` : ''}${v != null ? String(body).split('\n').map((l) => `<text:p>${spaces(l)}</text:p>`).join('') : ''}</table:table-cell>`;
      }
      flush();
      const rs = au.get('table-row', h ? `<style:table-row-properties style:row-height="${pt(h)}" style:use-optimal-row-height="false"/>` : `<style:table-row-properties style:row-height="${pt(DEF_H)}" style:use-optimal-row-height="true"/>`, '', 'ro');
      rows += `<table:table-row table:style-name="${rs}"${h === 0 ? ' table:visibility="collapse"' : out.has(r) ? ' table:visibility="filter"' : ''}>${x || '<table:table-cell/>'}</table:table-row>`;
    }
    // Limits often reach far below the data: write those rows in runs.
    const cuts = [...new Set((s.valids ?? []).flatMap((v) => v.at.flatMap((q) => [q.r1, q.r2 + 1])).filter((r) => r > u.r + 1))].sort((x, y) => x - y);
    for (let from = u.r + 1; cuts.length; from = cuts.shift()!) {
      const n = cuts[0] - from, last = limited(from);
      if (last < 0) { gap += n; continue; }
      fill();
      let x = '';
      for (let c = 0; c <= last; ) { const vn = limit(from, c); let z = c + 1; while (z <= last && limit(from, z) === vn) z++; x += `<table:table-cell${vn}${z - c > 1 ? ` table:number-columns-repeated="${z - c}"` : ''}/>`; c = z; }
      rows += `<table:table-row${n > 1 ? ` table:number-rows-repeated="${n}"` : ''}>${x}</table:table-row>`;
    }
    if (!rows) rows = '<table:table-row><table:table-cell/></table:table-row>';
    const shapes = (s.charts ?? []).filter((x) => x.chart).map((x) => `<draw:frame svg:x="${pt(x.x)}" svg:y="${pt(x.y)}" svg:width="${pt(x.w)}" svg:height="${pt(x.h)}">${au.chart(resolveChart(x.chart!, b, calc), x.w, x.h)}</draw:frame>`).join('');
    const ts = au.get('table', `<style:table-properties table:display="${!s.hidden}"/>`, '', 'ta');
    return `<table:table table:name="${esc(s.name)}" table:style-name="${ts}">${shapes ? `<table:shapes>${shapes}</table:shapes>` : ''}${cols}${rows}${odsConds(s, condStyle)}</table:table>`;
  }).join('');
  const names = Object.entries(b.names ?? {}).flatMap(([n, f]) => { const m = /^((?:'[^']+'|\w+)!)?(\$?[A-Z]+\$?\d+)(?::(\$?[A-Z]+\$?\d+))?$/i.exec(f); return m ? [`<table:named-range table:name="${esc(n)}" table:base-cell-address="$${esc((m[1] ?? 'Sheet1!').slice(0, -1))}.$A$1" table:cell-range-address="$${esc((m[1] ?? 'Sheet1!').slice(0, -1))}.${m[2]}${m[3] ? ':.' + m[3] : ''}"/>`] : []; }).join('');
  const styles = '<office:styles><style:default-style style:family="table-cell"><style:text-properties fo:font-family="Calibri" fo:font-size="11pt"/></style:default-style><style:style style:name="Default" style:family="table-cell"/>' + named.join('') + '</office:styles>';
  return odfZip(ext, `<office:automatic-styles>${[...nfs].map(([f, n]) => numStyle(n, f)).join('')}${au.xml()}</office:automatic-styles><office:body><office:spreadsheet>${odsValids(b)}${sheets}${names ? `<table:named-expressions>${names}</table:named-expressions>` : ''}${odsFilters(b)}</office:spreadsheet></office:body>`, styles, au, ext === 'fods', odsSettings(b));
}
