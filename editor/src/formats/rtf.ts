import { blankStrip, headings, pieces } from './docparts';
import type { Strip } from '../types';
import { A4, type DocData, type Node, type TextDefaults } from '../types';
import { baseFor, flattenLists, joinText, marksOf, nestLists, paraAttrs, paraOf, runOf, safeHref, type ListInfo, type Para, type Run } from './rich';
import { bytesToB64, parseDataUrl, round } from './xml';

type Tok = { t: 'open' | 'close' } | { t: 'word'; w: string; n?: number } | { t: 'text'; s: string } | { t: 'hex'; n: number };
const SKIP = new Set(['stylesheet', 'info', 'generator', 'header', 'footer', 'headerl', 'headerr', 'headerf', 'footerl', 'footerr', 'footerf', 'footnote', 'listtable', 'listoverridetable', 'revtbl', 'themedata', 'colorschememapping', 'latentstyles', 'datastore', 'xmlnstbl', 'rsidtbl', 'mmathPr', 'nonshppict', 'object', 'bkmkstart', 'bkmkend', 'pntext', 'listtext', 'annotation', 'atnid', 'atnauthor', 'filetbl', 'picprop', 'sp', 'shprslt', 'ud']);

function* lex(s: string): Generator<Tok> {
  const re = /([{}])|\\([a-zA-Z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z])|([^\\{}\r\n]+)|[\r\n]+/g;
  for (let m = re.exec(s); m; m = re.exec(s)) {
    if (m[1]) yield { t: m[1] === '{' ? 'open' : 'close' };
    else if (m[2]) {
      if (m[2] === 'bin' && m[3]) { re.lastIndex += +m[3]; continue; }
      yield { t: 'word', w: m[2], n: m[3] ? +m[3] : undefined };
    } else if (m[4]) yield { t: 'hex', n: parseInt(m[4], 16) };
    else if (m[5]) yield m[5] === '\n' || m[5] === '\r' ? { t: 'word', w: 'par' } : m[5] === '~' ? { t: 'text', s: '\u00a0' } : m[5] === '_' ? { t: 'text', s: '\u2011' } : m[5] === '*' ? { t: 'word', w: '*' } : /[\\{}]/.test(m[5]) ? { t: 'text', s: m[5] } : { t: 'text', s: '' };
    else if (m[6]) yield { t: 'text', s: m[6] };
  }
}

export function readRtf(bytes: Uint8Array): { data: DocData; lossy: string[] } {
  let src = '';
  for (let i = 0; i < bytes.length; i += 0x8000) src += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  if (!src.startsWith('{\\rtf')) throw new Error('This is not a valid RTF file.');
  const fonts: Record<number, string> = {}, colors: string[] = [], charsets: Record<number, number> = {};
  const page = { width: 612, height: 792, top: 72, right: 90, bottom: 72, left: 90 };
  let cp = 1252, deff = 0;
  type St = { dest: string; r: Run & { f?: number }; p: Para & { level?: number; intbl?: boolean; ls?: number; ilvl?: number; brk?: boolean }; uc: number; hidden?: boolean; field?: { inst: string } };
  let st: St = { dest: 'body', r: { size: 12, color: '#000000' }, p: { align: 'left', before: 0, after: 0, line: 1 }, uc: 1 };
  const stack: St[] = [];
  const CP: Record<number, number> = { 0: 1252, 128: 932, 129: 949, 134: 936, 136: 950, 161: 1253, 162: 1254, 163: 1258, 177: 1255, 178: 1256, 186: 1257, 204: 1251, 222: 874, 238: 1250 };
  const label: Record<number, string> = { 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 874: 'windows-874', 65001: 'utf-8', 10000: 'macintosh' };
  let pending: number[] = [], hi = 0, skipN = 0, star = false, fontName = '', col = { r: -1, g: 0, b: 0 };
  let runs: { text?: string; r: Run & { f?: number }; node?: Node }[] = [];
  const items: { p: St['p']; runs: typeof runs; table?: any }[] = [];
  let cells: { p: St['p']; runs: typeof runs }[][] = [], cell: { p: St['p']; runs: typeof runs }[] = [], edges: number[] = [];
  let pic: { kind: string; hex: string; w: number; h: number; sx: number; sy: number } | null = null;
  let legacyList = '';
  const lossy = new Set<string>();

  const flush = () => {
    if (!pending.length) return;
    const page = CP[charsets[st.r.f ?? deff]] ?? cp;
    let s: string;
    try { s = new TextDecoder(label[page] ?? `windows-${page}`).decode(new Uint8Array(pending)); } catch { s = String.fromCharCode(...pending); }
    pending = [];
    add(s);
  };
  const add = (s: string) => {
    if (!s) return;
    if (st.dest === 'font') { fontName += s; return; }
    if (st.dest === 'fldinst') { if (st.field) st.field.inst += s; return; }
    if (st.dest === 'pntxtb') { legacyList += s; return; }
    if (st.dest === 'pict') { if (pic) pic.hex += s; return; }
    if (st.dest !== 'body' || st.hidden) return;
    const href = /HYPERLINK\s+"([^"]+)"/.exec(st.field?.inst ?? '')?.[1];
    runs.push({ text: s, r: { ...st.r, link: href ? safeHref(href) ?? undefined : undefined } });
  };
  const endPara = () => {
    const it = { p: { ...st.p }, runs };
    runs = [];
    if (st.p.intbl) cell.push(it);
    else items.push(it);
    return it;
  };
  for (const k of lex(src)) {
    if (k.t !== 'hex') flush();
    if (k.t === 'open') { stack.push(st); st = { ...st, r: { ...st.r }, p: { ...st.p } }; star = false; continue; }
    if (k.t === 'close') {
      if (st.dest === 'pict' && pic && stack[stack.length - 1]?.dest !== 'pict') {
        const hexs = pic.hex.replace(/[^0-9a-f]/gi, '');
        const b = new Uint8Array(hexs.length >> 1);
        for (let i = 0; i < b.length; i++) b[i] = parseInt(hexs.substr(i * 2, 2), 16);
        if (pic.kind && b.length) runs.push({ r: {}, node: { type: 'image', attrs: { src: `data:image/${pic.kind};base64,${bytesToB64(b)}`, width: Math.round((pic.w / 15) * (pic.sx / 100)) || null, height: Math.round((pic.h / 15) * (pic.sy / 100)) || null } } });
        else lossy.add('some old-style pictures');
        pic = null;
      }
      const was = st;
      st = stack.pop() ?? st;
      if (was.dest === 'font' && st.dest !== 'font') fontName = '';
      continue;
    }
    if (k.t === 'hex') { if (skipN > 0) skipN--; else pending.push(k.n); continue; }
    if (k.t === 'text') {
      let s = k.s;
      if (skipN > 0) { const c = Math.min(skipN, s.length); s = s.slice(c); skipN -= c; }
      if (st.dest === 'colors') { if (s.includes(';')) { colors.push(col.r < 0 ? '' : '#' + [col.r, col.g, col.b].map((x) => x.toString(16).padStart(2, '0')).join('')); col = { r: -1, g: 0, b: 0 }; } continue; }
      if (st.dest === 'font' && s.includes(';')) { fonts[st.r.f ?? 0] = (fontName + s).split(';')[0].trim(); fontName = ''; continue; }
      if (/[\x80-\xff]/.test(s) && st.dest === 'body') { for (const c of s) pending.push(c.charCodeAt(0)); flush(); } else add(s);
      continue;
    }
    if (k.t !== 'word') continue;
    const { w, n } = k, on = n !== 0;
    if (w === '*') { star = true; continue; }
    if (SKIP.has(w)) { if (/^(header|footer)/.test(w)) lossy.add('headers and footers'); if (w === 'footnote') lossy.add('footnotes'); if (w === 'annotation') lossy.add('comments'); st.dest = 'skip'; continue; }
    const known = ['shppict', 'fldinst', 'pn', 'pntxtb', 'pntxta'].includes(w);
    if (star && !known) { st.dest = 'skip'; star = false; continue; }
    star = false;
    if (st.dest === 'skip') continue;
    switch (w) {
      case 'ansicpg': cp = n ?? 1252; break;
      case 'mac': cp = 10000; break;
      case 'deff': deff = n ?? 0; st.r.f = deff; break;
      case 'fonttbl': st.dest = 'font'; break;
      case 'colortbl': st.dest = 'colors'; break;
      case 'fcharset': if (st.dest === 'font') charsets[st.r.f ?? 0] = n ?? 0; break;
      case 'red': col.r = n ?? 0; break; case 'green': col.g = n ?? 0; break; case 'blue': col.b = n ?? 0; break;
      case 'f': st.r.f = n; break;
      case 'field': st.field = { inst: '' }; break;
      case 'fldinst': st.dest = 'fldinst'; break;
      case 'fldrslt': st.dest = 'body'; break;
      case 'pict': st.dest = 'pict'; pic = { kind: '', hex: '', w: 0, h: 0, sx: 100, sy: 100 }; break;
      case 'pngblip': if (pic) pic.kind = 'png'; break; case 'jpegblip': if (pic) pic.kind = 'jpeg'; break;
      case 'picwgoal': if (pic) pic.w = n ?? 0; break; case 'pichgoal': if (pic) pic.h = n ?? 0; break;
      case 'picscalex': if (pic) pic.sx = n ?? 100; break; case 'picscaley': if (pic) pic.sy = n ?? 100; break;
      case 'pn': st.dest = 'pn'; break;
      case 'pntxtb': st.dest = 'pntxtb'; st.p.ls = -1; break;
      case 'pntxta': st.dest = 'skip'; break;
      case 'uc': st.uc = n ?? 1; break;
      case 'u': {
        const c = (n ?? 0) < 0 ? (n ?? 0) + 65536 : n ?? 0;
        skipN = st.uc;
        if (c >= 0xd800 && c < 0xdc00) hi = c;
        else if (hi && c >= 0xdc00 && c < 0xe000) { add(String.fromCharCode(hi, c)); hi = 0; } else add(String.fromCharCode(c));
        break;
      }
      case 'plain': st.r = { size: 12, color: '#000000', f: deff }; break;
      case 'b': st.r.b = on; break; case 'i': st.r.i = on; break; case 'strike': st.r.s = on; break;
      case 'ul': case 'uldb': case 'uld': case 'ulw': st.r.u = on; break; case 'ulnone': st.r.u = false; break;
      case 'v': st.hidden = on; break;
      case 'fs': st.r.size = (n ?? 24) / 2; break;
      case 'cf': st.r.color = colors[n ?? 0] || '#000000'; break;
      case 'highlight': case 'chcbpat': case 'cb': st.r.hl = (n && colors[n]) || undefined; break;
      case 'super': st.r.va = on ? 'super' : undefined; break; case 'sub': st.r.va = on ? 'sub' : undefined; break; case 'nosupersub': st.r.va = undefined; break;
      case 'pard': st.p = { align: 'left', before: 0, after: 0, line: 1 }; break;
      case 'ql': st.p.align = 'left'; break; case 'qr': st.p.align = 'right'; break; case 'qc': st.p.align = 'center'; break; case 'qj': st.p.align = 'justify'; break;
      case 'li': st.p.indent = (n ?? 0) / 20; break; case 'fi': st.p.first = (n ?? 0) / 20; break;
      case 'sb': st.p.before = (n ?? 0) / 20; break; case 'sa': st.p.after = (n ?? 0) / 20; break;
      case 'sl': st.p.line = n && n > 0 ? round(n / 240, 3) : 1; break; case 'slmult': if (!n) st.p.line = 1; break;
      case 'outlinelevel': st.p.level = (n ?? 0) + 1; break;
      case 'ls': st.p.ls = n; break; case 'ilvl': st.p.ilvl = n; break;
      case 'pagebb': st.p.brk = true; break;
      case 'page': if (st.dest === 'body') runs.push({ r: {}, node: { type: 'pageBreak' } }); break;
      case 'line': if (st.dest === 'body') runs.push({ r: {}, node: { type: 'hardBreak' } }); break;
      case 'par': case 'sect': if (st.dest === 'body') endPara(); break;
      case 'tab': add('\t'); break;
      case 'emdash': add('—'); break; case 'endash': add('–'); break; case 'bullet': add('•'); break;
      case 'lquote': add('‘'); break; case 'rquote': add('’'); break; case 'ldblquote': add('“'); break; case 'rdblquote': add('”'); break;
      case 'intbl': st.p.intbl = true; break;
      case 'trowd': edges = []; break; case 'cellx': edges.push((n ?? 0) / 15); break;
      case 'cell': st.p.intbl = true; endPara(); cells.push(cell); cell = []; break;
      case 'row': {
        const last = items[items.length - 1];
        const row = { cells, edges: [...edges] };
        if (last?.table) last.table.push(row); else items.push({ p: {}, runs: [], table: [row] });
        cells = [];
        break;
      }
      case 'paperw': page.width = (n ?? 0) / 20; break; case 'paperh': page.height = (n ?? 0) / 20; break;
      case 'margl': page.left = (n ?? 0) / 20; break; case 'margr': page.right = (n ?? 0) / 20; break;
      case 'margt': page.top = (n ?? 0) / 20; break; case 'margb': page.bottom = (n ?? 0) / 20; break;
    }
  }
  flush();
  if (runs.length) endPara();
  // The most-used body formatting becomes the document default.
  const tally = (f: (r: Run & { f?: number }) => string) => { const m: Record<string, number> = {}; for (const i of items) for (const r of i.runs) if (r.text) m[f(r.r)] = (m[f(r.r)] ?? 0) + r.text.length; return Object.entries(m).sort((a, b) => b[1] - a[1])[0]?.[0]; };
  const D: TextDefaults = { font: tally((r) => fonts[r.f ?? deff] ?? '') || 'Times New Roman', size: +(tally((r) => String(r.size)) ?? 12), after: 0, line: 1, color: '#000000' };
  const toNode = (it: { p: St['p']; runs: typeof runs }): { node: Node; list?: ListInfo } => {
    const node: Node = it.p.level && it.p.level < 7 ? { type: 'heading', attrs: { level: it.p.level } } : { type: 'paragraph' };
    const list: ListInfo | undefined = it.p.ls && node.type === 'paragraph' ? { ordered: false, level: it.p.ilvl ?? 0, key: String(it.p.ls) } : undefined;
    const p = list ? { ...it.p, indent: 0, first: 0 } : it.p;
    const a = { ...paraAttrs(p, node, D), ...(it.p.brk ? { breakBefore: true } : {}) };
    if (Object.keys(a).length) node.attrs = { ...node.attrs, ...a };
    const b = baseFor(node, D);
    const c = joinText(it.runs.map((r) => r.node ?? { type: 'text', text: r.text, marks: marksOf({ ...r.r, font: fonts[r.r.f ?? deff] ?? D.font }, b) }));
    if (c.length) node.content = c;
    return { node, list };
  };
  const listKinds = /\\listtable/.test(src) ? listOrder(src) : {};
  const content = nestLists(items.map((it) => {
    if (it.table) {
      return { node: { type: 'table', content: it.table.map((r: any) => ({ type: 'tableRow', content: r.cells.map((c: any[], i: number) => {
        const w = r.edges[i] != null ? Math.round(r.edges[i] - (r.edges[i - 1] ?? 0)) : 0;
        return { type: 'tableCell', attrs: { colspan: 1, rowspan: 1, colwidth: w > 0 ? [w] : null }, content: c.length ? c.map((x) => toNode(x).node) : [{ type: 'paragraph' }] };
      }) })) } };
    }
    const n = toNode(it);
    if (n.list && it.p.ls! > 0) Object.assign(n.list, listKinds[it.p.ls!]);
    return n;
  }));
  return { data: { kind: 'doc', body: { type: 'doc', content: content.length ? content : [{ type: 'paragraph' }] }, page: page.width ? page : { ...A4 }, defaults: D }, lossy: [...lossy] };
}
/** \ls number -> what kind of list it is. */
function listOrder(src: string): Record<number, Partial<ListInfo>> {
  const byId: Record<string, Partial<ListInfo>> = {}, out: Record<number, Partial<ListInfo>> = {};
  const table = src.slice(src.indexOf('{\\*\\listtable'), src.indexOf('{\\*\\listoverridetable') > 0 ? src.indexOf('{\\*\\listoverridetable') : undefined);
  for (const l of table.split(/\{\\list(?=\\)/).slice(1)) { const id = /\\listid(-?\d+)/.exec(l)?.[1], nf = /\\levelnfc(\d+)/.exec(l)?.[1]; if (id) byId[id] = { ordered: nf !== '23' && nf !== '255', type: ({ 1: 'I', 2: 'i', 3: 'A', 4: 'a' } as Record<string, string>)[nf ?? ''] ?? '1', start: +(/\\levelstartat(\d+)/.exec(l)?.[1] ?? 1) }; }
  for (const m of src.matchAll(/\\listoverride\s*\\listid(-?\d+)[^{}]*?\\ls(\d+)/g)) if (byId[m[1]]) out[+m[2]] = byId[m[1]];
  return out;
}

export function writeRtf(d: DocData): Uint8Array {
  const D = d.defaults, fonts = [D.font], colors: string[] = [];
  const fi = (f: string) => { let i = fonts.indexOf(f); if (i < 0) i = fonts.push(f) - 1; return i; };
  const ci = (c: string) => { let i = colors.indexOf(c); if (i < 0) i = colors.push(c) - 1; return i + 1; };
  const tx = (s: string) => s.replace(/[\\{}]/g, '\\$&').replace(/\t/g, '\\tab ').replace(/[^\x00-\x7f]/g, (c) => `\\u${c.charCodeAt(0) > 32767 ? c.charCodeAt(0) - 65536 : c.charCodeAt(0)}?`);
  const inline = (n: Node) => {
    const b = baseFor(n, D);
    return (n.content ?? []).map((c) => {
      if (c.type === 'hardBreak') return '\\line ';
      if (c.type === 'pageBreak') return '\\page ';
      if (c.type === 'footnote') return `{\\super\\chftn{\\footnote\\pard\\plain\\fs20{\\super\\chftn} ${tx(c.attrs?.text ?? '').replace(/\n/g, '\\line ')}}}`;
      if (c.type === 'rawInline') return tx(c.attrs?.label ?? '');
      if (c.type === 'image') {
        const im = parseDataUrl(c.attrs?.src ?? '');
        if (!im || !/png|jpeg/.test(im.mime)) return '';
        return `{\\pict\\${im.mime === 'image/png' ? 'pngblip' : 'jpegblip'}\\picwgoal${Math.round((c.attrs!.width || 300) * 15)}\\pichgoal${Math.round((c.attrs!.height || 200) * 15)} ${Array.from(im.bytes, (x) => x.toString(16).padStart(2, '0')).join('')}}`;
      }
      const r = runOf(c.marks, b);
      const f = `\\f${fi(r.font!)}\\fs${Math.round(r.size! * 2)}\\cf${ci(r.link ? '#0563c1' : r.color!)}${r.b ? '\\b' : ''}${r.i ? '\\i' : ''}${r.u || r.link ? '\\ul' : ''}${r.s ? '\\strike' : ''}${r.hl ? `\\chshdng0\\chcbpat${ci(r.hl)}\\cb${ci(r.hl)}` : ''}${r.va ? `\\${r.va}` : ''}`;
      const t = `{${f} ${tx(c.text ?? '')}}`;
      return r.link && safeHref(r.link) ? `{\\field{\\*\\fldinst HYPERLINK "${tx(r.link)}"}{\\fldrslt ${t}}}` : t;
    }).join('');
  };
  const para = (n: Node, pre = '', post = '\\par\n', tbl = false) => {
    const w = paraOf(n, D);
    return `\\pard${tbl ? '\\intbl' : ''}\\q${{ left: 'l', right: 'r', center: 'c', justify: 'j' }[w.align] ?? 'l'}\\sb${Math.round(w.before * 20)}\\sa${Math.round(w.after * 20)}\\sl${Math.round(w.line * 240)}\\slmult1${pre || `\\li${Math.round(w.indent * 20)}\\fi${Math.round(w.first * 20)}`}${n.attrs?.breakBefore ? '\\pagebb' : ''}${n.type === 'heading' ? `\\outlinelevel${(n.attrs?.level ?? 1) - 1}` : ''}\\plain ${inline(n)}${post}`;
  };
  const kinds: { id: number; ordered: boolean; type: string; start: number }[] = [];
  const blocks = (nodes: Node[], tbl = false): string[] => {
    const ids = new Map<number, number>();
    return flattenLists(nodes).flatMap(({ node, list }) => {
      if (node.type === 'table') {
        return ['\\pard' + (node.content ?? []).map((r) => {
          const cs = r.content ?? [], total = (d.page.width - d.page.left - d.page.right) * 20;
          let x = 0;
          const defs = cs.map((c) => { x += c.attrs?.colwidth?.every(Boolean) && c.attrs.colwidth.length ? c.attrs.colwidth.reduce((a: number, b: number) => a + b, 0) * 15 : total / cs.length; return `${['t', 'l', 'b', 'r'].map((s) => `\\clbrdr${s}\\brdrs\\brdrw10`).join('')}${c.attrs?.background ? `\\clcbpat${ci(c.attrs.background)}` : ''}\\cellx${Math.round(x)}`; }).join('');
          return `\\trowd\\trgaph108${defs}${cs.map((c) => { const b = blocks(c.content ?? [], true); return b.map((p, i) => (i === b.length - 1 ? p.replace(/\\par\n$/, '\\cell\n') : p)).join(''); }).join('')}\\row\n`;
        }).join('')];
      }
      if (node.type === 'horizontalRule') return ['\\pard\\brdrb\\brdrs\\brdrw10\\par\n'];
      if (node.type === 'image') return [para({ type: 'paragraph', content: [node] }, '', undefined, tbl)];
      if (node.type === 'toc') return headings(d.body).map((h) => para({ type: 'paragraph', attrs: { after: 4, indent: (h.level - 1) * 14 }, content: [{ type: 'text', text: h.text }] }, '', undefined, tbl));
      if (node.type === 'rawBlock') return node.attrs?.label ? [para({ type: 'paragraph', content: [{ type: 'text', text: node.attrs.label }] }, '', undefined, tbl)] : [];
      if (node.type === 'codeBlock') return (node.content?.map((c) => c.text).join('') ?? '').split('\n').map((l) => para({ type: 'paragraph', attrs: { after: 0 }, content: [{ type: 'text', text: l, marks: [{ type: 'code' }] }] }, '', undefined, tbl));
      let pre = '';
      if (list) {
        if (!ids.has(list.id)) { kinds.push({ id: kinds.length + 1, ordered: list.ordered, type: list.type, start: list.start }); ids.set(list.id, kinds.length); }
        pre = `${list.first ? `\\ls${ids.get(list.id)}\\ilvl${Math.min(8, list.level)}\\fi-360` : ''}\\li${720 * (list.level + 1)}`;
      }
      return [para(node, pre, undefined, tbl)];
    });
  };
  const body = blocks(d.body.content ?? []).join('');
  const nfc = (k: (typeof kinds)[0]) => (k.ordered ? { a: 4, A: 3, i: 2, I: 1 }[k.type] ?? 0 : 23);
  const lt = kinds.map((k) => `{\\list\\listtemplateid${k.id}${Array.from({ length: 9 }, (_, i) => `{\\listlevel\\levelnfc${nfc(k)}\\leveljc0\\levelfollow0\\levelstartat${k.start}{\\leveltext${k.ordered ? `\\'02\\'0${i}.` : "\\'01\\u8226 ?"};}{\\levelnumbers${k.ordered ? "\\'01" : ''};}\\fi-360\\li${720 * (i + 1)}}`).join('')}\\listid${1000 + k.id}}`).join('');
  const lo = kinds.map((k) => `{\\listoverride\\listid${1000 + k.id}\\listoverridecount0\\ls${k.id}}`).join('');
  const P = d.page, t = (x: number) => Math.round(x * 20), wide = P.width - P.left - P.right;
  const strip = (k: string, s?: Strip) => (blankStrip(s) ? '' : `{\\${k}\\pard\\tqc\\tx${t(wide / 2)}\\tqr\\tx${t(wide)}\\plain\\fs20 ${s!.map((x) => pieces(x).map((p) => (p === '{page}' ? '{\\field{\\*\\fldinst PAGE}{\\fldrslt 1}}' : p === '{pages}' ? '{\\field{\\*\\fldinst NUMPAGES}{\\fldrslt 1}}' : tx(p))).join('')).join('\\tab ')}\\par}\n`);
  const out = `{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0{\\fonttbl${fonts.map((f, i) => `{\\f${i}\\fnil\\fcharset0 ${tx(f)};}`).join('')}}{\\colortbl;${colors.map((c) => `\\red${parseInt(c.slice(1, 3), 16)}\\green${parseInt(c.slice(3, 5), 16)}\\blue${parseInt(c.slice(5, 7), 16)};`).join('')}}${kinds.length ? `{\\*\\listtable${lt}}{\\*\\listoverridetable${lo}}` : ''}\\paperw${t(P.width)}\\paperh${t(P.height)}\\margl${t(P.left)}\\margr${t(P.right)}\\margt${t(P.top)}\\margb${t(P.bottom)}\n${strip('header', d.header)}${strip('footer', d.footer)}${body}}`;
  return new TextEncoder().encode(out);
}
