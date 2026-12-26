import { attr, kids, round } from './xml';

/** Evaluate an ODF enhanced-geometry path into an SVG path in a 0..100 box. Returns null if it can't. */
export function enhancedPath(g: Element, w: number, h: number): string | null {
  const vb = (attr(g, 'viewBox') ?? '0 0 21600 21600').split(/[\s,]+/).map(Number);
  const mods = (attr(g, 'modifiers') ?? '').trim().split(/\s+/).map(Number);
  const eq = new Map(kids(g, 'equation').map((e) => [attr(e, 'name') ?? '', attr(e, 'formula') ?? '0']));
  const consts: Record<string, number> = { left: vb[0], top: vb[1], right: vb[0] + vb[2], bottom: vb[1] + vb[3], width: vb[2], height: vb[3], logwidth: w * 26.46, logheight: h * 26.46, xstretch: 0, ystretch: 0, hasstroke: 1, hasfill: 1, pi: Math.PI };
  const memo = new Map<string, number>();
  const F: Record<string, (...a: number[]) => number> = { sin: Math.sin, cos: Math.cos, tan: Math.tan, atan: Math.atan, atan2: Math.atan2, sqrt: Math.sqrt, abs: Math.abs, min: Math.min, max: Math.max, if: (c, a, b) => (c > 0 ? a : b) };
  const value = (src: string): number => {
    const T = src.match(/\?[\w-]+|\$\d+|[a-z][a-z0-9]*|\d*\.?\d+(?:e[-+]?\d+)?|[-+*/(),]/gi) ?? [];
    let i = 0;
    const add = (): number => { let v = mul(); while (T[i] === '+' || T[i] === '-') v = T[i++] === '+' ? v + mul() : v - mul(); return v; };
    const mul = (): number => { let v = un(); while (T[i] === '*' || T[i] === '/') { if (T[i++] === '*') v *= un(); else { const d = un(); v = d ? v / d : 0; } } return v; };
    const un = (): number => (T[i] === '-' ? (i++, -un()) : T[i] === '+' ? (i++, un()) : atom());
    const atom = (): number => {
      const t = T[i++] ?? '0';
      if (t === '(') { const v = add(); i++; return v; }
      if (t[0] === '?') return ref(t.slice(1));
      if (t[0] === '$') return mods[+t.slice(1)] ?? 0;
      if (/^[a-z]/i.test(t)) {
        if (T[i] === '(') { i++; const a = [add()]; while (T[i] === ',') { i++; a.push(add()); } i++; return F[t]?.(...a) ?? 0; }
        return consts[t] ?? 0;
      }
      return parseFloat(t);
    };
    return add();
  };
  const ref = (n: string): number => { if (!memo.has(n)) { memo.set(n, 0); memo.set(n, value(eq.get(n) ?? '0')); } return memo.get(n)!; };

  const toks = (attr(g, 'enhanced-path') ?? '').match(/[A-Za-z](?![\w])|\?[\w-]+|\$\d+|-?\d*\.?\d+(?:e[-+]?\d+)?/g) ?? [];
  if (!toks.length) return null;
  const X = (v: number) => round(((v - vb[0]) / (vb[2] || 1)) * 100), Y = (v: number) => round(((v - vb[1]) / (vb[3] || 1)) * 100);
  let out = '', cx = 0, cy = 0;
  const to = (c: string, ...p: number[]) => { out += c + p.map((v, i) => (i % 2 ? Y(v) : X(v))).join(' '); cx = p[p.length - 2]; cy = p[p.length - 1]; };
  /** Elliptical arc as short lines; `a` and `b` are parametric angles in radians. */
  const arc = (x: number, y: number, rx: number, ry: number, a: number, b: number, first: string) => {
    const n = Math.max(2, Math.ceil(Math.abs(b - a) / (Math.PI / 24)));
    for (let i = 0; i <= n; i++) { const t = a + ((b - a) * i) / n; to(i ? 'L' : first, x + rx * Math.cos(t), y + ry * Math.sin(t)); }
  };
  const N: Record<string, number> = { M: 2, L: 2, C: 6, Q: 4, Z: 0, N: 0, F: 0, S: 0, A: 8, B: 8, W: 8, V: 8, X: 2, Y: 2, U: 6, T: 6, G: 4 };
  for (let i = 0; i < toks.length; ) {
    const c = toks[i++];
    if (!(c in N)) return null;
    if (c === 'Z') { out += 'Z'; continue; }
    if (!N[c]) continue;
    let q = 0;
    while (i < toks.length && !/^[A-Za-z]$/.test(toks[i])) {
      const p = toks.slice(i, i + N[c]).map((t) => (t[0] === '?' ? ref(t.slice(1)) : t[0] === '$' ? mods[+t.slice(1)] ?? 0 : parseFloat(t)));
      if (p.length < N[c]) return null;
      i += N[c];
      if ('MLCQ'.includes(c)) to(c === 'M' && q ? 'L' : c, ...p);
      else if (c === 'X' || c === 'Y') {
        const k = 0.5523, [x, y] = p, horiz = (c === 'X') === (q % 2 === 0);
        horiz ? to('C', cx + (x - cx) * k, cy, x, y + (cy - y) * k, x, y) : to('C', cx, cy + (y - cy) * k, x + (cx - x) * k, y, x, y);
      } else if (c === 'U' || c === 'T') { const a = (p[4] * Math.PI) / 180, b = (p[5] * Math.PI) / 180; arc(p[0], p[1], p[2], p[3], a, b <= a ? b + 2 * Math.PI : b, c === 'U' ? 'M' : 'L'); }
      else if (c === 'G') { const a = (p[2] * Math.PI) / 180, s = (p[3] * Math.PI) / 180; arc(cx - p[0] * Math.cos(a), cy - p[1] * Math.sin(a), p[0], p[1], a, a + s, 'L'); }
      else {
        const x = (p[0] + p[2]) / 2, y = (p[1] + p[3]) / 2, rx = Math.abs(p[2] - p[0]) / 2 || 1, ry = Math.abs(p[3] - p[1]) / 2 || 1;
        const a = Math.atan2((p[5] - y) / ry, (p[4] - x) / rx);
        let b = Math.atan2((p[7] - y) / ry, (p[6] - x) / rx);
        // A/B run counter-clockwise, W/V clockwise (y grows downwards).
        if (c === 'W' || c === 'V') { while (b <= a + 1e-6) b += 2 * Math.PI; } else while (b >= a - 1e-6) b -= 2 * Math.PI;
        arc(x, y, rx, ry, a, b, c === 'A' || c === 'W' ? 'L' : 'M');
      }
      q++;
    }
  }
  return /NaN|Infinity/.test(out) ? null : out;
}
