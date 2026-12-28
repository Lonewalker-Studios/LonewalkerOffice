/** Filters, colour rules and typing limits: what they mean, apart from any file format. */
import type { CellStyle, Cond, Merge, Scalar, Sheet, SheetData, SheetFilter, Valid } from '../types';
import { a1, Calc, FErr, format, parseInput, shiftFormula } from './formula';

export const inside = (q: Merge, r: number, c: number) => r >= q.r1 && r <= q.r2 && c >= q.c1 && c <= q.c2;
export const rangeText = (q: Merge) => a1(q.r1, q.c1) + (q.r1 !== q.r2 || q.c1 !== q.c2 ? ':' + a1(q.r2, q.c2) : '');
const empty = (v: unknown) => v == null || v === '';
/** A cell as the filter list shows it. */
export function shown(b: SheetData, calc: Calc, si: number, r: number, c: number): string {
  const x = b.sheets[si].rows[r]?.[c];
  return x ? format(x.f != null ? calc.get(si, r, c) : x.v, b.styles[x.s ?? 0]?.nf).text : '';
}
/** Rows the sheet's filter leaves out. */
export function filteredOut(b: SheetData, calc: Calc, si: number): Set<number> {
  const f = b.sheets[si].filter, out = new Set<number>();
  if (!f) return out;
  const keep = Object.entries(f.cols).map(([c, v]) => [+c, new Set(v.map((x) => x.toLowerCase()))] as const);
  if (keep.length) for (let r = f.r1 + 1; r <= f.r2; r++) if (keep.some(([c, v]) => !v.has(shown(b, calc, si, r, c).toLowerCase()))) out.add(r);
  return out;
}
export const filterFor = (f: SheetFilter, c: number, vals: string[] | null): SheetFilter => { const cols = { ...f.cols }; if (vals) cols[c] = vals; else delete cols[c]; return { ...f, cols }; };

/** Typed text as a formula operand: numbers and formulas as they are, everything else quoted. */
export function operand(t: string): string {
  t = t.trim();
  if (t[0] === '=') return t.slice(1);
  const v = parseInput(t).v;
  return typeof v === 'number' ? String(v) : typeof v === 'boolean' ? String(v).toUpperCase() : `"${t.replace(/"/g, '""')}"`;
}
export const operandText = (f = '') => (/^"(?:[^"]|"")*"$/.test(f) ? f.slice(1, -1).replace(/""/g, '"') : /^-?[\d.]+$/.test(f) || !f ? f : '=' + f);

const mix = (a: string, b: string, t: number) => '#' + [1, 3, 5].map((i) => Math.round(parseInt(a.slice(i, i + 2), 16) * (1 - t) + parseInt(b.slice(i, i + 2), 16) * t).toString(16).padStart(2, '0')).join('');
export interface Look { style?: CellStyle; bar?: { color: string; part: number } }
/** Works out the colour rules of one sheet. Whole-range facts, such as the largest number, are found once. */
export class Rules {
  private facts = new Map<Cond, { nums: number[]; count: Map<string, number> }>();
  constructor(private b: SheetData, private calc: Calc, private si: number) {}
  private fact(k: Cond) {
    let f = this.facts.get(k);
    if (!f) {
      f = { nums: [], count: new Map() };
      const rows = this.b.sheets[this.si].rows;
      for (const r in rows) for (const c in rows[r]) if (k.at.some((q) => inside(q, +r, +c))) {
        const v = this.calc.get(this.si, +r, +c);
        if (typeof v === 'number') f.nums.push(v);
        if (!empty(v)) { const t = String(v).toLowerCase(); f.count.set(t, (f.count.get(t) ?? 0) + 1); }
      }
      f.nums.sort((a, b) => a - b);
      this.facts.set(k, f);
    }
    return f;
  }
  private value(k: Cond, f: string | undefined, r: number, c: number) { return this.calc.run(shiftFormula(f ?? '""', r - Math.min(...k.at.map((q) => q.r1)), c - Math.min(...k.at.map((q) => q.c1))), this.si, r, c); }
  look(r: number, c: number): Look | null {
    const list = this.b.sheets[this.si].conds;
    if (!list) return null;
    let out: Look = {};
    for (const k of list) {
      if (!k.at.some((q) => inside(q, r, c))) continue;
      const v = this.calc.get(this.si, r, c);
      if (k.kind === 'scale' || k.kind === 'bar') {
        const { nums } = this.fact(k);
        if (typeof v !== 'number' || !nums.length) continue;
        const lo = nums[0], hi = nums[nums.length - 1], cs = k.colors ?? ['#ffffff', '#63be7b'];
        if (k.kind === 'bar') { const z = Math.min(0, lo); out = { ...out, bar: { color: cs[0], part: hi === z ? 0 : Math.max(0, (v - z) / (hi - z)) } }; continue; }
        const mid = nums[(nums.length - 1) >> 1] * 0.5 + nums[nums.length >> 1] * 0.5;
        const t = (a: number, z: number) => (z === a ? 0 : Math.min(1, Math.max(0, (v - a) / (z - a))));
        const bg = cs.length < 3 ? mix(cs[0], cs[1], t(lo, hi)) : v <= mid ? mix(cs[0], cs[1], t(lo, mid)) : mix(cs[1], cs[2], t(mid, hi));
        out = { ...out, style: { bg, ...out.style } };
      } else if (this.test(k, v, r, c)) { out = { ...out, style: { ...k.style, ...out.style } }; if (k.stop) break; }
    }
    return out.style || out.bar ? out : null;
  }
  private test(k: Cond, v: Scalar | FErr, r: number, c: number): boolean {
    if (k.kind === 'formula') { const x = this.value(k, k.a, r, c); return typeof x === 'number' ? x !== 0 : x === true; }
    if (empty(v) || v instanceof FErr) return false;
    if (k.kind === 'text') return String(v).toLowerCase().includes(String(k.a ?? '').toLowerCase());
    if (k.kind === 'dup') return this.fact(k).count.get(String(v).toLowerCase())! > 1;
    if (k.kind === 'top' || k.kind === 'bottom') {
      const { nums } = this.fact(k), n = Math.min(nums.length, Math.max(1, +(k.a ?? 10) || 10));
      return typeof v === 'number' && (k.kind === 'top' ? v >= nums[nums.length - n] : v <= nums[n - 1]);
    }
    return compare(v, k.op ?? '>', this.value(k, k.a, r, c), k.b == null ? null : this.value(k, k.b, r, c));
  }
}
function compare(v: Scalar, op: string, a: Scalar | FErr, b: Scalar | FErr): boolean {
  if (a instanceof FErr || b instanceof FErr) return false;
  const d = (x: Scalar) => (typeof v === typeof x ? (typeof v === 'string' ? v.localeCompare(x as string, undefined, { sensitivity: 'accent' }) : +v! - +x!) : typeof v === 'string' ? 1 : -1);
  switch (op) {
    case '>': return d(a) > 0; case '<': return d(a) < 0; case '>=': return d(a) >= 0; case '<=': return d(a) <= 0; case '=': return d(a) === 0; case '<>': return d(a) !== 0;
    case 'between': return d(a) >= 0 && d(b) <= 0; case 'outside': return d(a) < 0 || d(b) > 0;
  }
  return false;
}

export const validAt = (s: Sheet, r: number, c: number): Valid | undefined => s.valids?.find((v) => v.at.some((q) => inside(q, r, c)));
/** The choices of a dropdown, from the rule itself or from cells. */
export function choices(b: SheetData, calc: Calc, si: number, v: Valid): string[] {
  if (/^"/.test(v.a)) return operandText(v.a).split(',').map((x) => x.trim()).filter(Boolean);
  const m = /^(?:(.*)!)?(\$?[A-Z]+\$?\d+)(?::(\$?[A-Z]+\$?\d+))?$/i.exec(b.names?.[v.a] ?? v.a);
  if (!m) return [];
  const s = m[1] ? b.sheets.findIndex((x) => x.name.toLowerCase() === m[1].replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase()) : si;
  const at = (t: string) => { const q = /([A-Z]+)(\d+)$/i.exec(t.replace(/\$/g, ''))!; return { r: +q[2] - 1, c: [...q[1].toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1 }; };
  if (s < 0) return [];
  const p = at(m[2]), z = at(m[3] ?? m[2]), out: string[] = [];
  for (let r = p.r; r <= Math.min(z.r, p.r + 2000); r++) for (let c = p.c; c <= Math.min(z.c, p.c + 50); c++) { const t = shown(b, calc, s, r, c); if (t) out.push(t); }
  return [...new Set(out)];
}
/** Why a typed value isn't allowed, or null if it is. */
export function refuse(b: SheetData, calc: Calc, si: number, r: number, c: number, val: Scalar): string | null {
  const v = validAt(b.sheets[si], r, c);
  if (!v || empty(val)) return null;
  if (v.kind === 'list') return choices(b, calc, si, v).some((x) => x.toLowerCase() === format(val, b.styles[b.sheets[si].rows[r]?.[c]?.s ?? 0]?.nf).text.toLowerCase() || x === String(val)) ? null : v.message || 'Choose one of the items in the list.';
  const x = v.kind === 'length' ? String(val).length : val;
  const ok = typeof x === 'number' && (v.kind !== 'whole' || Number.isInteger(x)) && compare(x, v.op, calc.run(v.a, si, r, c), v.b == null ? null : calc.run(v.b, si, r, c));
  return ok ? null : v.message || `This cell needs ${{ whole: 'a whole number', decimal: 'a number', date: 'a date', length: 'text with a length' }[v.kind]} ${OPS[v.op]} ${operandText(v.a)}${v.b != null ? ` and ${operandText(v.b)}` : ''}.`;
}
export const OPS: Record<string, string> = { between: 'between', outside: 'not between', '=': 'equal to', '<>': 'different from', '>': 'more than', '<': 'less than', '>=': 'at least', '<=': 'at most' };
