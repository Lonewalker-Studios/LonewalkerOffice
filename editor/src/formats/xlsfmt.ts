import * as XLSX from 'xlsx';
import type { Border, CellStyle, SheetData } from '../types';
import { styleIndex } from '../sheet/ops';

const PAL = '000000 ffffff ff0000 00ff00 0000ff ffff00 ff00ff 00ffff 800000 008000 000080 808000 800080 008080 c0c0c0 808080 9999ff 993366 ffffcc ccffff 660066 ff8080 0066cc ccccff 000080 ff00ff ffff00 00ffff 800080 800000 008080 0000ff 00ccff ccffff ccffcc ffff99 99ccff ff99cc cc99ff ffcc99 3366ff 33cccc 99cc00 ffcc00 ff9900 ff6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333'.split(' ').map((c) => '#' + c);
const LINES = ['', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];

/** SheetJS reads values from .xls but not how cells look; pick fonts, fills and borders out of the BIFF8 records. */
export function addXlsStyles(bytes: Uint8Array, data: SheetData): SheetData {
  try {
    const cfb = XLSX.CFB.read(bytes, { type: 'array' } as any), e = XLSX.CFB.find(cfb, 'Workbook') as any;
    if (!e) return data;
    const b = Uint8Array.from(e.content), v = new DataView(b.buffer), u16 = (o: number) => v.getUint16(o, true), u32 = (o: number) => v.getUint32(o, true);
    const pal = PAL.slice(), fonts: CellStyle[] = [], xfs: CellStyle[] = [], raw: number[] = [], starts = new Map<number, number>();
    const col = (i: number) => (i >= 8 && i < 64 ? pal[i - 8] : i < 8 ? PAL[i] : undefined);
    let sheet = -1, n = 0;
    const cells: { s: number; r: number; c: number; x: number }[] = [];
    for (let o = 0; o + 4 <= b.length; ) {
      const t = u16(o), l = u16(o + 2), p = o + 4;
      if (t === 0x809) sheet = starts.get(o) ?? (sheet < 0 && !o ? -1 : -2);
      else if (t === 0x85) { starts.set(u32(p), (b[p + 5] & 15) === 0 ? n++ : (n++, -2)); }
      else if (t === 0x92) for (let i = 0; i < u16(p); i++) pal[i] = '#' + [0, 1, 2].map((k) => b[p + 2 + i * 4 + k].toString(16).padStart(2, '0')).join('');
      else if (t === 0x31) {
        const fl = u16(p + 2), len = b[p + 14], wide = b[p + 15] & 1, name = new TextDecoder(wide ? 'utf-16le' : 'latin1').decode(b.subarray(p + 16, p + 16 + len * (wide ? 2 : 1)));
        fonts.push({ size: u16(p) / 20, i: !!(fl & 2), s: !!(fl & 8), b: u16(p + 6) >= 600, u: !!b[p + 10], font: name, color: String(u16(p + 4)) });
        if (fonts.length === 4) fonts.push({}); // index 4 is never used
      } else if (t === 0xe0) raw.push(p);
      else if (sheet >= 0) {
        if ([0xfd, 0x203, 0x27e, 0x201, 0x06, 0x205, 0xd6, 0x204].includes(t)) cells.push({ s: sheet, r: u16(p), c: u16(p + 2), x: u16(p + 4) });
        else if (t === 0xbd) for (let i = 0, c = u16(p + 2); 4 + i * 6 + 2 < l - 2; i++) cells.push({ s: sheet, r: u16(p), c: c + i, x: u16(p + 4 + i * 6) });
        else if (t === 0xbe) for (let i = 0, c = u16(p + 2); 4 + i * 2 < l - 2; i++) cells.push({ s: sheet, r: u16(p), c: c + i, x: u16(p + 4 + i * 2) });
      }
      o = p + l;
    }
    for (const p of raw) {
      const f = fonts[u16(p)] ?? {}, a = b[p + 6], d1 = u32(p + 10), d2 = u32(p + 14), fc = u16(p + 18), h = a & 7, va = (a >> 4) & 7;
      const bd = (w: number, c: number): Border | undefined => (w ? { w: LINES[w] ?? 'thin', c: col(c) ?? '#000000' } : undefined);
      const border = { l: bd(d1 & 15, (d1 >> 16) & 127), r: bd((d1 >> 4) & 15, (d1 >> 23) & 127), t: bd((d1 >> 8) & 15, d2 & 127), b: bd((d1 >> 12) & 15, (d2 >> 7) & 127) };
      const color = col(+(f.color ?? 32767));
      const s: CellStyle = {
        ...f, color: color === '#000000' ? undefined : color, bg: (d2 >>> 26) & 63 ? col(fc & 127) : undefined,
        align: h === 1 ? 'left' : h === 2 ? 'center' : h === 3 ? 'right' : undefined, valign: va === 0 ? 'top' : va === 1 ? 'middle' : undefined, wrap: !!(a & 8),
        border: Object.values(border).some(Boolean) ? (Object.fromEntries(Object.entries(border).filter(([, x]) => x)) as CellStyle['border']) : undefined,
      };
      const base = fonts[0] ?? {};
      if (s.font === base.font) delete s.font;
      if (s.size === base.size) delete s.size;
      xfs.push(s);
    }
    const memo = new Map<string, number>(), rows = data.sheets.map((s) => ({ ...s.rows }));
    for (const { s, r, c, x } of cells) {
      if (!data.sheets[s] || !xfs[x]) continue;
      const old = rows[s][r]?.[c], k = `${old?.s ?? 0}:${x}`;
      if (!memo.has(k)) { let i: number; [data, i] = styleIndex(data, { ...data.styles[old?.s ?? 0], ...xfs[x] }); memo.set(k, i); }
      const i = memo.get(k)!;
      if (i) rows[s][r] = { ...rows[s][r], [c]: { ...old, s: i } };
    }
    return { ...data, sheets: data.sheets.map((s, i) => ({ ...s, rows: rows[i] })) };
  } catch { return data; }
}
