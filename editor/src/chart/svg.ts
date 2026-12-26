import { esc } from '../formats/xml';
import { format } from '../sheet/formula';
import type { Chart, ChartSeries } from '../types';
import { chartLabel, fontSize, isPie } from './model';

/** Validated for colour-blind readers in this order; see also the ring and gap around marks below. */
export const PALETTE = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
const isHex = (c: unknown): c is string => typeof c === 'string' && /^#[0-9a-f]{6}$/i.test(c);
/** Past the eighth, the same hues come back lighter. */
export function seriesColor(i: number, own?: string | null): string {
  if (isHex(own)) return own;
  const c = PALETTE[i % 8], k = Math.min(0.6, Math.floor(i / 8) * 0.35);
  return k ? '#' + [1, 3, 5].map((p) => { const v = parseInt(c.slice(p, p + 2), 16); return Math.round(v + (255 - v) * k).toString(16).padStart(2, '0'); }).join('') : c;
}
const INK = '#333333', DIM = '#666666', LINE = '#e3e3e3', BASE = '#a8a8a8';
const FONT = 'Calibri, Carlito, Arial, sans-serif';
const ok = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v);
const F = (n: number) => String(Math.round(n * 100) / 100);
const wide = (s: string, fs: number) => { let n = 0; for (const c of s) n += /[ilj.,'| ]/.test(c) ? 0.28 : /[mwMW]/.test(c) ? 0.82 : c > '\u2e80' ? 1 : /[A-Z]/.test(c) ? 0.6 : 0.5; return n * fs; };
const cut = (s: string, fs: number, w: number) => { if (wide(s, fs) <= w) return s; let t = s; while (t && wide(t + '…', fs) > w) t = t.slice(0, -1); return t ? t.trimEnd() + '…' : ''; };

function scale(lo: number, hi: number, n: number): { lo: number; hi: number; ticks: number[] } {
  if (lo === hi) { hi = lo > 0 ? lo : lo + 1; lo = Math.min(0, lo); if (lo === hi) hi = 1; }
  const raw = (hi - lo) / Math.max(1, n), p = 10 ** Math.floor(Math.log10(raw)), step = [1, 2, 2.5, 5, 10].map((k) => k * p).find((s) => s >= raw * 0.999)!;
  const a = Math.floor(lo / step + 1e-9), z = Math.ceil(hi / step - 1e-9);
  return { lo: a * step, hi: z * step, ticks: Array.from({ length: Math.min(60, z - a + 1) }, (_, i) => +((a + i) * step).toPrecision(12)) };
}
const plain = (v: number) => format(+v.toPrecision(10)).text;
function tickText(ticks: number[], nf?: string): (v: number) => string {
  if (nf && /[%$€£¥]/.test(nf)) return (v) => format(v, nf.replace(/\.0+(?=[^0]|$)/g, ticks.some((t) => Math.abs(t * (/%/.test(nf) ? 100 : 1)) % 1 > 1e-9) ? '$&' : '')).text;
  const big = Math.max(...ticks.map(Math.abs));
  if (big < 10000) return (v) => v.toLocaleString('en-US', { maximumFractionDigits: 6 });
  return (v) => { const [d, u] = big >= 1e12 ? [1e12, 'T'] : big >= 1e9 ? [1e9, 'B'] : big >= 1e6 ? [1e6, 'M'] : [1e3, 'K']; return v ? `${+(v / d).toPrecision(6)}${u}` : '0'; };
}

/** Draw a chart as a standalone SVG, used on screen, on paper and in web pages. */
export function chartSvg(c: Chart, width: number, height: number): string {
  const w = Math.max(40, +width || 40), h = Math.max(30, +height || 30), fs = fontSize(c) * (4 / 3), k = fs / 12, pad = fs * 0.9;
  const out: string[] = [];
  const text = (x: number, y: number, s: string, o: { a?: 'start' | 'middle' | 'end'; size?: number; fill?: string; bold?: boolean } = {}) => out.push(`<text x="${F(x)}" y="${F(y)}" font-size="${F(o.size ?? fs)}" text-anchor="${o.a ?? 'start'}" fill="${o.fill ?? DIM}"${o.bold ? ' font-weight="600"' : ''}>${esc(s)}</text>`);
  const tip = (s: string) => `<title>${esc(s)}</title>`;
  const val = (v: number) => (c.nf ? format(v, c.nf).text : plain(v));
  let top = pad, bottom = h - pad;
  const left = pad, right = w - pad;
  if (c.title) { text(w / 2, top + fs, cut(c.title, fs * 1.35, w - pad * 2), { a: 'middle', size: fs * 1.35, fill: INK, bold: true }); top += fs * 2; }
  const S = (c.series ?? []).filter((s) => s && Array.isArray(s.values)), pie = isPie(c.type), n = Math.max(0, ...S.map((s) => s.values.length)), cats = Array.from({ length: n }, (_, i) => String(c.cats?.[i] || i + 1));
  const color = (s: ChartSeries, i: number) => seriesColor(i, s.color);
  const wrap = () => `<svg xmlns="http://www.w3.org/2000/svg" width="${F(w)}" height="${F(h)}" viewBox="0 0 ${F(w)} ${F(h)}" role="img" aria-label="${esc(chartLabel(c))}" font-family="${FONT}"><rect width="100%" height="100%" fill="#ffffff"/>${out.join('')}</svg>`;

  const legend = (items: { name: string; color: string; line?: boolean }[]) => {
    const key = fs * 0.75, gap = fs * 1.2, rows: { items: typeof items; w: number }[] = [{ items: [], w: 0 }], max = right - left;
    for (const it of items) { const name = cut(it.name, fs, Math.min(max * 0.6, fs * 16)), iw = key + fs * 0.4 + wide(name, fs) + gap; let r = rows[rows.length - 1]; if (r.items.length && r.w + iw - gap > max) rows.push((r = { items: [], w: 0 })); r.items.push({ ...it, name }); r.w += iw; }
    const show = rows.slice(0, Math.max(1, Math.floor((h * 0.3) / (fs * 1.5))));
    bottom -= show.length * fs * 1.5;
    show.forEach((r, i) => { let x = left + (max - r.w + gap) / 2; const y = bottom + fs * 0.6 + (i + 0.5) * fs * 1.5; for (const it of r.items) { out.push(it.line ? `<path d="M${F(x)} ${F(y)}h${F(key)}" stroke="${it.color}" stroke-width="${F(2 * k)}"/>` : `<rect x="${F(x)}" y="${F(y - key / 2)}" width="${F(key)}" height="${F(key)}" rx="${F(2 * k)}" fill="${it.color}"/>`); x += key + fs * 0.4; text(x, y + fs * 0.34, it.name); x += wide(it.name, fs) + gap; } });
    bottom -= fs * 0.4;
  };

  if (!S.some((s) => s.values.some(ok))) { text(w / 2, (top + bottom) / 2, 'No numbers to show yet', { a: 'middle' }); return wrap(); }

  if (pie) {
    const s = S[0], parts = s.values.map((v, i) => ({ v: ok(v) && v > 0 ? v : 0, i, name: cats[i] })), sum = parts.reduce((a, p) => a + p.v, 0), hue = (i: number) => seriesColor(i, s.points?.[i]);
    legend(parts.map((p) => ({ name: p.name, color: hue(p.i) })));
    const r = Math.max(4, Math.min(right - left, bottom - top) / 2), cx = w / 2, cy = (top + bottom) / 2, inner = c.type === 'doughnut' ? r * 0.58 : 0;
    let a = -Math.PI / 2;
    for (const p of parts) {
      if (!p.v || !sum) continue;
      const share = p.v / sum, b = a + share * Math.PI * 2, P = (q: number, t: number) => `${F(cx + q * Math.cos(t))} ${F(cy + q * Math.sin(t))}`, big = +(share > 0.5), note = `${p.name}: ${val(p.v)} (${Math.round(share * 1000) / 10}%)`;
      const d = share > 0.9999
        ? `M${F(cx - r)} ${F(cy)}a${F(r)} ${F(r)} 0 1 0 ${F(2 * r)} 0a${F(r)} ${F(r)} 0 1 0 ${F(-2 * r)} 0Z${inner ? `M${F(cx - inner)} ${F(cy)}a${F(inner)} ${F(inner)} 0 1 1 ${F(2 * inner)} 0a${F(inner)} ${F(inner)} 0 1 1 ${F(-2 * inner)} 0Z` : ''}`
        : inner ? `M${P(r, a)}A${F(r)} ${F(r)} 0 ${big} 1 ${P(r, b)}L${P(inner, b)}A${F(inner)} ${F(inner)} 0 ${big} 0 ${P(inner, a)}Z` : `M${F(cx)} ${F(cy)}L${P(r, a)}A${F(r)} ${F(r)} 0 ${big} 1 ${P(r, b)}Z`;
      out.push(`<path d="${d}" fill="${hue(p.i)}" stroke="#ffffff" stroke-width="${F(2 * k)}" stroke-linejoin="round">${tip(note)}</path>`);
      const t = `${Math.round(share * 100)}%`, at = inner ? (r + inner) / 2 : r * 0.68, mid = (a + b) / 2, [R, G, B] = [1, 3, 5].map((q) => parseInt(hue(p.i).slice(q, q + 2), 16));
      if (2 * at * Math.sin(Math.min(Math.PI, share * Math.PI * 2) / 2) > wide(t, fs) + 4 * k && (inner ? r - inner : r) > fs * 1.8) out.push(`<text x="${F(cx + at * Math.cos(mid))}" y="${F(cy + at * Math.sin(mid) + fs * 0.34)}" font-size="${F(fs)}" text-anchor="middle" fill="${(R * 0.299 + G * 0.587 + B * 0.114) > 150 ? '#1a1a1a' : '#ffffff'}" pointer-events="none">${t}</text>`);
      a = b;
    }
    return wrap();
  }

  const xy = c.type === 'scatter', flat = c.type === 'bar', stacks = c.type === 'column' || flat || c.type === 'area', lineOf = (s: ChartSeries) => c.type === 'line' || (c.type === 'column' && !!s.line);
  if (S.length > 1) legend(S.map((s, i) => ({ name: s.name || `Series ${i + 1}`, color: color(s, i), line: lineOf(s) })));
  // Stacked values become [from, to] pairs; everything else grows from zero.
  const pct = c.stacked === 'percent' && stacks, stk = !!c.stacked && stacks, span: [number, number][][] = S.map(() => []);
  for (let i = 0; i < n; i++) {
    let up = 0, dn = 0;
    const tot = pct ? S.reduce((a, s) => a + (ok(s.values[i]) && !lineOf(s) ? Math.abs(s.values[i]!) : 0), 0) || 1 : 1;
    S.forEach((s, j) => { const v = (ok(s.values[i]) ? s.values[i]! : 0) / (pct && !lineOf(s) ? tot : 1); if (!stk || lineOf(s)) span[j][i] = [0, v]; else if (v >= 0 || c.type === 'area') { span[j][i] = [up, up + v]; up += v; } else { span[j][i] = [dn, dn + v]; dn += v; } });
  }
  const flatVals = S.flatMap((s, j) => s.values.flatMap((v, i) => (ok(v) ? [span[j][i][1]] : [])));
  let lo = Math.min(...flatVals), hi = Math.max(...flatVals);
  if (stacks || lo <= 0 || (hi - lo) > hi * 0.1667) lo = Math.min(0, lo);
  if (stacks) hi = Math.max(0, hi);
  if (pct) { lo = lo < 0 ? -1 : 0; hi = hi > 0 ? 1 : 0; }

  const X = (s: ChartSeries, i: number) => (s.xs ? (ok(s.xs[i]) ? s.xs[i]! : null) : i + 1);
  const across = flat ? right - left : bottom - top, vs = scale(lo, hi, Math.max(2, Math.min(6, Math.floor(across / (fs * (flat ? 5 : 3))))));
  const vt = pct ? (v: number) => `${Math.round(v * 100)}%` : tickText(vs.ticks, c.nf);
  const room = flat ? Math.min((right - left) * 0.35, Math.max(...cats.map((t) => wide(t, fs)))) : Math.max(...vs.ticks.map((t) => wide(vt(t), fs)));
  const x0 = left + room + fs * 0.6, x1 = right - (flat || xy ? wide(vt(vs.hi), fs) / 2 : 0), y0 = top + fs * 0.4;
  // Names too long for their slot are tilted, and get extra room below.
  const band = (x1 - x0) / n, longest = Math.max(...cats.map((t) => wide(t, fs))), tilt = !flat && !xy && n <= 24 && band > fs * 1.2 && longest > band - fs * 0.3, tall = Math.min(longest, fs * 8, (bottom - top) * 0.45);
  const y1 = bottom - fs * 1.7 - (tilt ? Math.max(0, tall * 0.64 - fs * 0.4) : 0);
  if (x1 - x0 < 10 || y1 - y0 < 10) return wrap();
  const V = (v: number) => (flat ? x0 + ((v - vs.lo) / (vs.hi - vs.lo)) * (x1 - x0) : y1 - ((v - vs.lo) / (vs.hi - vs.lo)) * (y1 - y0));
  for (const t of vs.ticks) {
    const p = V(t), base = Math.abs(t) < 1e-12;
    out.push(`<path d="${flat ? `M${F(p)} ${F(y0)}V${F(y1)}` : `M${F(x0)} ${F(p)}H${F(x1)}`}" stroke="${base ? BASE : LINE}" stroke-width="${F(k)}"/>`);
    if (flat) text(p, y1 + fs * 1.25, vt(t), { a: 'middle' }); else text(x0 - fs * 0.5, p + fs * 0.34, vt(t), { a: 'end' });
  }

  if (xy) {
    const all = S.flatMap((s) => s.values.flatMap((v, i) => (ok(v) && X(s, i) != null ? [X(s, i)!] : [])));
    let a = Math.min(...all), b = Math.max(...all);
    if (!all.length) return wrap();
    if (a > 0 && b - a > b * 0.1667) a = 0;
    const xs = scale(a, b, Math.max(2, Math.min(8, Math.floor((x1 - x0) / (fs * 5))))), P = (v: number) => x0 + ((v - xs.lo) / (xs.hi - xs.lo)) * (x1 - x0), xt = tickText(xs.ticks);
    for (const t of xs.ticks) { out.push(`<path d="M${F(P(t))} ${F(y0)}V${F(y1)}" stroke="${LINE}" stroke-width="${F(k)}"/>`); text(P(t), y1 + fs * 1.25, xt(t), { a: 'middle' }); }
    S.forEach((s, j) => s.values.forEach((v, i) => { const q = X(s, i); if (ok(v) && q != null) out.push(`<circle cx="${F(P(q))}" cy="${F(V(v))}" r="${F(4.5 * k)}" fill="${color(s, j)}" stroke="#ffffff" stroke-width="${F(1.5 * k)}">${tip(`${s.name ? s.name + ': ' : ''}${plain(q)}, ${val(v)}`)}</circle>`); }));
    return wrap();
  }

  const slot = (flat ? y1 - y0 : x1 - x0) / n, mid = (i: number) => (flat ? y0 + ((c.up ? n - 1 - i : i) + 0.5) * slot : x0 + (i + 0.5) * slot);
  // Show as many labels as fit; shorten the rest.
  const need = flat ? fs * 1.3 : Math.min(Math.max(...cats.map((t) => wide(t, fs))) + fs * 0.6, fs * 7), every = Math.max(1, Math.ceil(need / slot));
  const step = !flat && n <= 12 && slot > fs * 2.4 ? 1 : every;
  if (tilt) for (let i = 0; i < n; i++) out.push(`<text transform="translate(${F(mid(i) + fs * 0.3)} ${F(y1 + fs * 0.9)}) rotate(-40)" font-size="${F(fs)}" text-anchor="end" fill="${DIM}">${esc(cut(cats[i], fs, Math.min(tall, (mid(i) - left) / 0.77 + fs)))}</text>`);
  else for (let i = 0; i < n; i += step) flat ? text(x0 - fs * 0.5, mid(i) + fs * 0.34, cut(cats[i], fs, room), { a: 'end' }) : text(mid(i), y1 + fs * 1.25, cut(cats[i], fs, slot * step - fs * 0.3), { a: 'middle' });

  const note = (s: ChartSeries, i: number, v: number) => tip(`${s.name ? s.name + ', ' : ''}${cats[i]}: ${val(v)}`);
  const bars = S.map((s, j) => ({ s, j })).filter(({ s }) => !lineOf(s) && c.type !== 'area');
  if (bars.length) {
    const m = stk ? 1 : bars.length, gap = Math.min(2 * k, slot * 0.05), thick = Math.max(1, Math.min(34 * k, (slot * 0.72 - gap * (m - 1)) / m)), start = -(thick * m + gap * (m - 1)) / 2;
    for (let i = 0; i < n; i++) bars.forEach(({ s, j }, b) => {
      const v = s.values[i];
      if (!ok(v) || !v) return;
      const [from, to] = span[j][i], p = mid(i) + start + (stk ? 0 : b * (thick + gap)), a = V(from), z = V(to), dir = Math.sign(z - a), len = Math.abs(z - a), last = !stk || !bars.slice(b + 1).some(({ s: q }) => ok(q.values[i]) && Math.sign(q.values[i]!) === Math.sign(v));
      const e = a + dir * Math.max(0.5, len - (last ? 0 : Math.min(gap || 1, len / 3))), r = last ? Math.min(4 * k, thick / 2, len) : 0;
      out.push(`<path d="${flat ? `M${F(a)} ${F(p)}H${F(e - dir * r)}Q${F(e)} ${F(p)} ${F(e)} ${F(p + r)}V${F(p + thick - r)}Q${F(e)} ${F(p + thick)} ${F(e - dir * r)} ${F(p + thick)}H${F(a)}Z` : `M${F(p)} ${F(a)}V${F(e - dir * r)}Q${F(p)} ${F(e)} ${F(p + r)} ${F(e)}H${F(p + thick - r)}Q${F(p + thick)} ${F(e)} ${F(p + thick)} ${F(e - dir * r)}V${F(a)}Z`}" fill="${color(s, j)}">${note(s, i, v)}</path>`);
    });
  }
  const pts = (s: ChartSeries, j: number) => s.values.map((v, i) => (ok(v) ? { x: mid(i), y: V(span[j][i][1]), b: V(span[j][i][0]), v, i } : null));
  const runs = (p: ReturnType<typeof pts>) => p.reduce<NonNullable<(typeof p)[0]>[][]>((a, q) => { if (!q) a.push([]); else a[a.length - 1].push(q); return a; }, [[]]).filter((r) => r.length);
  const draw = (s: ChartSeries, j: number) => {
    const p = pts(s, j), hue = color(s, j), dots = n <= 24;
    for (const r of runs(p)) {
      const d = r.map((q, i) => `${i ? 'L' : 'M'}${F(q.x)} ${F(q.y)}`).join('');
      if (c.type === 'area') out.push(`<path d="${d}${[...r].reverse().map((q) => `L${F(q.x)} ${F(q.b)}`).join('')}Z" fill="${hue}" fill-opacity="${stk ? 0.8 : 0.16}"/>`);
      out.push(`<path d="${d}" fill="none" stroke="${stk ? '#ffffff' : hue}" stroke-width="${F(2 * k)}" stroke-linejoin="round" stroke-linecap="round"/>`);
    }
    for (const q of p) if (q) out.push(`<g>${note(s, q.i, q.v)}<circle cx="${F(q.x)}" cy="${F(q.y)}" r="${F(10 * k)}" fill="${hue}" fill-opacity="0"/>${(dots && c.type !== 'area') || runs(p).some((r) => r.length === 1 && r[0] === q) ? `<circle cx="${F(q.x)}" cy="${F(q.y)}" r="${F(4 * k)}" fill="${hue}" stroke="#ffffff" stroke-width="${F(1.5 * k)}"/>` : ''}</g>`);
  };
  S.forEach((s, j) => { if (c.type === 'area' || lineOf(s)) draw(s, j); });
  return wrap();
}
/** The chart as a PNG, for formats that only know pictures. Null where there is no canvas. */
export function chartPng(c: Chart, w: number, h: number): Promise<string | null> {
  return new Promise((done) => {
    let cx: CanvasRenderingContext2D | null = null;
    const cv = document.createElement('canvas');
    try { cx = cv.getContext('2d'); } catch { /* not in this browser */ }
    if (!cx) return done(null);
    cv.width = w * 2; cv.height = h * 2;
    const im = new Image();
    im.onerror = () => done(null);
    im.onload = () => { cx!.drawImage(im, 0, 0, cv.width, cv.height); done(cv.toDataURL('image/png')); };
    im.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(chartSvg(c, w, h));
  });
}
