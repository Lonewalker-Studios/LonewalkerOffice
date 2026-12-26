import { AlignCenter, AlignLeft, AlignRight, ArrowDownAZ, ArrowUpAZ, Baseline, Bold, Check, Grid2x2, Hash, Italic, PaintBucket, Plus, Rows3, Sigma, TableCellsMerge, Trash2, Underline, WrapText, X as Close } from 'lucide-react';
import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { sheetIndex, type EditorProps } from '../app/App';
import { ask, Btn, Colors, FONTS, Item, Pop, Sep, SIZES, tell } from '../app/ui';
import { ChartPop, EditChartBtn, editChart } from '../chart/ChartDialog';
import { chartFromRange, chartLabel, chartRange, findRef, refOf, region, renameChartRefs, resolveChart } from '../chart/model';
import { chartSvg } from '../chart/svg';
import { fontStack } from '../formats/rich';
import { newSheet, uid, type Border, type Cell, type CellStyle, type ChartType, type Sheet, type SheetChart, type SheetData } from '../types';
import { a1, Calc, colName, editText, format, FErr, FUNCTION_NAMES, makeCell, MAXC, MAXR, parseA1, parseRange, renameInFormula, shiftFormula } from './formula';
import { applyStyle, cover, DEF_H, DEF_W, norm, parseTsv, setCells, setSheet, shiftLines, styleIndex, used, type Rect } from './ops';

type Pos = { r: number; c: number };
const HEAD_W = 46, HEAD_H = 25;
/** Running totals of row or column sizes, so any index maps to a pixel offset and back. */
function layout(n: number, sizes: Record<number, number>, def: number) {
  const o = new Float64Array(n + 1);
  for (let i = 0; i < n; i++) o[i + 1] = o[i] + (sizes[i] ?? def);
  return o;
}
function find(o: Float64Array, v: number) { let lo = 0, hi = o.length - 2; while (lo < hi) { const m = (lo + hi + 1) >> 1; if (o[m] <= v) lo = m; else hi = m - 1; } return Math.max(0, lo); }
let copiedChart: SheetChart | null = null;
const FORMATS: [string, string | undefined][] = [['Automatic', undefined], ['Number', '#,##0.00'], ['Whole number', '#,##0'], ['Currency', '"$"#,##0.00'], ['Percent', '0.00%'], ['Date', 'yyyy-mm-dd'], ['Time', 'h:mm AM/PM'], ['Plain text', '@']];

export const cellCss = (s: CellStyle | undefined, v: unknown, color?: string): React.CSSProperties => {
  const b = (x?: Border) => (x ? `${x.w === 'thick' ? 3 : x.w === 'medium' ? 2 : x.w === 'double' ? 3 : 1}px ${x.w === 'double' ? 'double' : /dash/i.test(x.w) ? 'dashed' : x.w === 'dotted' ? 'dotted' : 'solid'} ${x.c}` : undefined);
  return {
    fontWeight: s?.b ? 700 : undefined, fontStyle: s?.i ? 'italic' : undefined, textDecoration: [s?.u && 'underline', s?.s && 'line-through'].filter(Boolean).join(' ') || undefined,
    color: color ?? s?.color ?? (s?.bg ? '#000000' : undefined), background: s?.bg, fontFamily: s?.font ? fontStack(s.font) : undefined, fontSize: s?.size ? `${s.size}pt` : undefined,
    justifyContent: { left: 'flex-start', center: 'center', right: 'flex-end' }[s?.align ?? (typeof v === 'number' ? 'right' : typeof v === 'boolean' || v instanceof FErr ? 'center' : 'left')],
    textAlign: s?.align, alignItems: { top: 'flex-start', middle: 'center', bottom: 'flex-end' }[s?.valign ?? 'bottom'], whiteSpace: s?.wrap ? 'pre-wrap' : 'pre', overflowWrap: s?.wrap ? 'anywhere' : undefined,
    borderTop: b(s?.border?.t), borderRight: b(s?.border?.r), borderBottom: b(s?.border?.b), borderLeft: b(s?.border?.l),
  };
};

export default function SheetEditor({ data, onChange, onApi }: EditorProps<SheetData>) {
  const [book, setBook] = useState(data);
  const [si, setSi] = useState(() => Math.max(0, data.sheets.findIndex((s) => !s.hidden)));
  const [anchor, setAnchor] = useState<Pos>({ r: 0, c: 0 });
  const [head, setHead] = useState<Pos>({ r: 0, c: 0 });
  const [edit, setEdit] = useState<{ text: string; at: 'cell' | 'bar'; caret?: number } | null>(null);
  const [view, setView] = useState({ x: 0, y: 0, w: 800, h: 600 });
  const [extra, setExtra] = useState({ r: 100, c: 26 });
  const [drag, setDrag] = useState<{ axis: 'r' | 'c'; i: number; size: number } | null>(null);
  const [chartId, setChart] = useState<string | null>(null);
  const [ghost, setGhost] = useState<SheetChart | null>(null);
  const [fillTo, setFillTo] = useState<Rect | null>(null);
  const undo = useRef<{ b: SheetData; si: number }[]>([]), redo = useRef<{ b: SheetData; si: number }[]>([]);
  const grid = useRef<HTMLDivElement>(null), cellInput = useRef<HTMLTextAreaElement>(null), bar = useRef<HTMLInputElement>(null);
  const clip = useRef<{ text: string; book: SheetData; si: number; rect: Rect; cut: boolean } | null>(null);
  const sheet = book.sheets[si] ?? book.sheets[0];
  sheetIndex.current = si;

  const calc = useMemo(() => new Calc(book), [book]);
  const u = useMemo(() => used(sheet), [sheet]);
  const picked = sheet.charts?.find((c) => c.id === chartId);
  const far = (k: 'x' | 'y', s: 'w' | 'h', def: number) => Math.ceil(Math.max(0, ...(sheet.charts ?? []).map((c) => c[k] + c[s])) / def) + 4;
  const rows = Math.min(MAXR, Math.max(u.r + 30, far('y', 'h', DEF_H), extra.r, head.r + 5)), cols = Math.min(MAXC, Math.max(u.c + 5, far('x', 'w', DEF_W), extra.c, head.c + 3));
  const rh = drag?.axis === 'r' ? { ...sheet.rowH, [drag.i]: drag.size } : sheet.rowH, cw = drag?.axis === 'c' ? { ...sheet.colW, [drag.i]: drag.size } : sheet.colW;
  const Y = useMemo(() => layout(rows, rh, DEF_H), [rows, sheet.rowH, drag]), X = useMemo(() => layout(cols, cw, DEF_W), [cols, sheet.colW, drag]);
  const sel = useMemo(() => cover(sheet, norm(anchor, head)), [sheet, anchor, head]);
  const active = sheet.merges.find((m) => anchor.r >= m.r1 && anchor.r <= m.r2 && anchor.c >= m.c1 && anchor.c <= m.c2);
  const ar = active?.r1 ?? anchor.r, ac = active?.c1 ?? anchor.c;
  const cell = sheet.rows[ar]?.[ac], style = book.styles[cell?.s ?? 0] ?? {};

  const commit = useCallback((b: SheetData, nsi = si) => {
    if (b === book && nsi === si) return;
    undo.current.push({ b: book, si }); if (undo.current.length > 200) undo.current.shift();
    redo.current = [];
    setBook(b); setSi(nsi); onChange(b);
  }, [book, si, onChange]);
  const travel = useCallback((from: typeof undo, to: typeof undo) => {
    const s = from.current.pop();
    if (!s) return;
    to.current.push({ b: book, si });
    setEdit(null); setBook(s.b); setSi(Math.min(s.si, s.b.sheets.length - 1)); onChange(s.b);
  }, [book, si, onChange]);
  useEffect(() => { onApi({ undo: () => travel(undo, redo), redo: () => travel(redo, undo), canUndo: undo.current.length > 0, canRedo: redo.current.length > 0 }); }, [book, travel, onApi]);

  useEffect(() => {
    const g = grid.current!;
    const f = () => setView({ x: g.scrollLeft, y: g.scrollTop, w: g.clientWidth, h: g.clientHeight });
    const o = new ResizeObserver(f);
    o.observe(g);
    g.addEventListener('scroll', f, { passive: true });
    return () => { o.disconnect(); g.removeEventListener('scroll', f); };
  }, []);
  // Grow the grid as the user nears its edge.
  useEffect(() => {
    if (view.y + view.h > Y[rows] - 200 && rows < MAXR) setExtra((e) => ({ ...e, r: rows + 100 }));
    if (view.x + view.w > X[cols] - 200 && cols < MAXC) setExtra((e) => ({ ...e, c: cols + 26 }));
  }, [view]);
  useEffect(() => { if (!edit) grid.current?.focus({ preventScroll: true }); }, [edit === null, si]);
  useLayoutEffect(() => {
    if (!edit) return;
    const el = edit.at === 'cell' ? cellInput.current : bar.current;
    if (el && document.activeElement !== el) { el.focus(); const n = edit.caret ?? edit.text.length; el.setSelectionRange(n, n); }
  }, [edit?.at, edit === null]);

  const reveal = (p: Pos) => {
    const g = grid.current!;
    const x1 = X[Math.min(p.c, cols - 1)], x2 = X[Math.min(p.c + 1, cols)], y1 = Y[Math.min(p.r, rows - 1)], y2 = Y[Math.min(p.r + 1, rows)];
    if (x1 < g.scrollLeft) g.scrollLeft = x1; else if (x2 > g.scrollLeft + g.clientWidth - HEAD_W) g.scrollLeft = x2 - g.clientWidth + HEAD_W + 2;
    if (y1 < g.scrollTop) g.scrollTop = y1; else if (y2 > g.scrollTop + g.clientHeight - HEAD_H) g.scrollTop = y2 - g.clientHeight + HEAD_H + 2;
  };
  const go = (p: Pos, extend = false) => {
    setChart(null);
    p = { r: Math.max(0, Math.min(MAXR - 1, p.r)), c: Math.max(0, Math.min(MAXC - 1, p.c)) };
    if (!extend) setAnchor(p);
    setHead(p); reveal(p);
  };
  const begin = (text?: string, at: 'cell' | 'bar' = 'cell') => setEdit({ text: text ?? editText(cell, style), at });
  /** Put typed text into the active cell, or into the whole selection with Ctrl+Enter. */
  const finish = (move?: Pos, all = false) => {
    if (!edit) return;
    let b = book;
    const list: { r: number; c: number; cell: Cell | undefined }[] = [], area = all ? sel : { r1: ar, c1: ac, r2: ar, c2: ac };
    if (all || edit.text !== editText(cell, style)) {
      for (let r = area.r1; r <= area.r2; r++) for (let c = area.c1; c <= area.c2; c++) {
        const m = makeCell(edit.text, sheet.rows[r]?.[c], book.styles);
        if (m.cell?.f != null) { m.cell.f = closeParens(m.cell.f); if (r !== ar || c !== ac) m.cell.f = shiftFormula(m.cell.f, r - ar, c - ac); }
        if (m.nf && m.cell) { let i; [b, i] = styleIndex(b, { ...b.styles[m.cell.s ?? 0], nf: m.nf }); m.cell.s = i; }
        list.push({ r, c, cell: m.cell });
      }
      commit(setSheet(b, si, setCells(sheet, list)));
    }
    setEdit(null);
    if (move) go(move);
  };
  const clear = () => {
    const list: { r: number; c: number; cell: Cell | undefined }[] = [];
    for (const r in sheet.rows) if (+r >= sel.r1 && +r <= sel.r2) for (const c in sheet.rows[r]) if (+c >= sel.c1 && +c <= sel.c2) { const s = sheet.rows[r][c].s; list.push({ r: +r, c: +c, cell: s ? { s } : undefined }); }
    if (list.length) commit(setSheet(book, si, setCells(sheet, list)));
  };
  const look = (p: Partial<CellStyle>) => commit(applyStyle(book, si, sel, p));

  const key = (e: React.KeyboardEvent) => {
    if (edit || e.target !== grid.current) return;
    const ctrl = e.ctrlKey || e.metaKey, from = e.shiftKey ? head : { r: ar, c: ac };
    const step = (dr: number, dc: number) => {
      e.preventDefault();
      let p = { r: from.r + dr, c: from.c + dc };
      if (!e.shiftKey && active) p = { r: dr > 0 ? active.r2 + 1 : p.r, c: dc > 0 ? active.c2 + 1 : p.c };
      if (ctrl) { // jump to the edge of the data
        const has = (r: number, c: number) => { const x = sheet.rows[r]?.[c]; return !!x && (x.v != null || x.f != null); };
        p = { ...from };
        const inside = has(p.r, p.c) && has(p.r + dr, p.c + dc), lr = Math.max(u.r, 0), lc = Math.max(u.c, 0);
        do { p = { r: p.r + dr, c: p.c + dc }; } while (p.r >= 0 && p.c >= 0 && p.r <= lr && p.c <= lc && (inside ? has(p.r + dr, p.c + dc) : !has(p.r, p.c)));
        p = { r: Math.max(0, Math.min(p.r, Math.max(lr, from.r))), c: Math.max(0, Math.min(p.c, Math.max(lc, from.c))) };
      }
      // Skip hidden rows and columns.
      while (sheet.rowH[p.r] === 0 && dr) p.r += dr;
      while (sheet.colW[p.c] === 0 && dc) p.c += dc;
      go(p, e.shiftKey);
    };
    if (picked) {
      const nudge = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as Record<string, number[]>)[e.key], s = e.shiftKey ? 10 : 2;
      if (nudge) { e.preventDefault(); return putChart({ ...picked, x: Math.max(0, picked.x + nudge[0] * s), y: Math.max(0, picked.y + nudge[1] * s) }); }
      if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); return dropChart(); }
      if (e.key === 'Escape') return setChart(null);
      if (e.key === 'Enter') { e.preventDefault(); return void changeChart(picked); }
      if (!ctrl) return;
      if (!/^[zyac]$/i.test(e.key)) return;
    }
    const page = Math.max(1, Math.floor(view.h / DEF_H) - 2);
    switch (e.key) {
      case 'ArrowUp': return step(-1, 0); case 'ArrowDown': return step(1, 0); case 'ArrowLeft': return step(0, -1); case 'ArrowRight': return step(0, 1);
      case 'PageUp': e.preventDefault(); return go({ r: from.r - page, c: from.c }, e.shiftKey);
      case 'PageDown': e.preventDefault(); return go({ r: from.r + page, c: from.c }, e.shiftKey);
      case 'Home': e.preventDefault(); return go({ r: ctrl ? 0 : from.r, c: 0 }, e.shiftKey);
      case 'End': e.preventDefault(); return go({ r: ctrl ? Math.max(0, u.r) : from.r, c: Math.max(0, u.c) }, e.shiftKey);
      case 'Enter': e.preventDefault(); return go({ r: ar + (e.shiftKey ? -1 : 1), c: ac });
      case 'Tab': e.preventDefault(); return go({ r: ar, c: ac + (e.shiftKey ? -1 : 1) });
      case 'F2': e.preventDefault(); return begin();
      case 'Delete': case 'Backspace': e.preventDefault(); return clear();
      case 'Escape': clip.current = null; return;
    }
    if (ctrl && !e.altKey) {
      const k = e.key.toLowerCase();
      const act = { b: () => look({ b: !style.b }), i: () => look({ i: !style.i }), u: () => look({ u: !style.u }), z: () => (e.shiftKey ? travel(redo, undo) : travel(undo, redo)), y: () => travel(redo, undo), a: () => { setAnchor({ r: 0, c: 0 }); setHead({ r: Math.max(0, u.r), c: Math.max(0, u.c) }); }, d: () => fill(sel, { ...sel, r1: sel.r1 }, true) }[k];
      if (act) { e.preventDefault(); act(); }
      return;
    }
    if (e.key.length === 1 && !e.altKey) { e.preventDefault(); begin(e.key); }
  };
  const editKey = (e: React.KeyboardEvent) => {
    e.stopPropagation();
    if (e.nativeEvent.isComposing) return;
    if (e.key === 'Escape') { e.preventDefault(); setEdit(null); }
    else if (e.key === 'Enter' && e.altKey && edit?.at === 'cell') { e.preventDefault(); const t = e.currentTarget as HTMLTextAreaElement, n = t.selectionStart; setEdit({ ...edit, text: edit.text.slice(0, n) + '\n' + edit.text.slice(t.selectionEnd) }); requestAnimationFrame(() => t.setSelectionRange(n + 1, n + 1)); }
    else if (e.key === 'Enter') { e.preventDefault(); e.ctrlKey ? finish(undefined, true) : finish({ r: (active?.r2 ?? ar) + (e.shiftKey ? -1 : 1), c: ac }); }
    else if (e.key === 'Tab') { e.preventDefault(); if (hints.length) complete(hints[0]); else finish({ r: ar, c: (active?.c2 ?? ac) + (e.shiftKey ? -1 : 1) }); }
  };

  /* ---- clipboard ---- */
  useEffect(() => {
    const on = () => document.activeElement === grid.current;
    const show = (r: number, c: number) => { const x = sheet.rows[r]?.[c]; return x ? format(x.f != null ? calc.get(si, r, c) : x.v, book.styles[x.s ?? 0]?.nf).text : ''; };
    const copy = (e: ClipboardEvent, cut: boolean) => {
      if (!on()) return;
      e.preventDefault();
      if (picked) { copiedChart = picked; clip.current = null; e.clipboardData!.setData('text/plain', words(picked)); if (cut) dropChart(); return; }
      const r2 = Math.min(sel.r2, Math.max(u.r, sel.r1)), c2 = Math.min(sel.c2, Math.max(u.c, sel.c1)), lines: string[] = [];
      for (let r = sel.r1; r <= r2; r++) { const l: string[] = []; for (let c = sel.c1; c <= c2; c++) { const t = show(r, c); l.push(/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t); } lines.push(l.join('\t')); }
      const text = lines.join('\n');
      e.clipboardData!.setData('text/plain', text);
      clip.current = { text, book, si, rect: { ...sel, r2, c2 }, cut };
    };
    const c1 = (e: ClipboardEvent) => copy(e, false), c2 = (e: ClipboardEvent) => copy(e, true);
    const paste = (e: ClipboardEvent) => {
      if (!on()) return;
      e.preventDefault();
      const text = (e.clipboardData?.getData('text/plain') ?? '').replace(/\r\n?/g, '\n');
      if (copiedChart && text === words(copiedChart)) { const { part: _p, was: _w, ...c } = copiedChart; const n = { ...c, id: uid(), x: c.x + 24, y: c.y + 24 }; commit(setSheet(book, si, { ...sheet, charts: [...(sheet.charts ?? []), n] })); return setChart(n.id); }
      if (!text && !clip.current) return;
      const k = clip.current, list: { r: number; c: number; cell: Cell | undefined }[] = [];
      let b = book, h: number, w: number;
      if (k && k.text === text) {
        const src = k.book.sheets[k.si];
        h = k.rect.r2 - k.rect.r1 + 1; w = k.rect.c2 - k.rect.c1 + 1;
        // Repeat the copied block to fill a larger selection.
        const nh = k.cut ? 1 : Math.max(1, Math.floor((sel.r2 - sel.r1 + 1) / h)), nw = k.cut ? 1 : Math.max(1, Math.floor((sel.c2 - sel.c1 + 1) / w));
        if (nh * nw * h * w > 500000) return;
        if (k.cut && k.si === si) for (let r = 0; r < h; r++) for (let c = 0; c < w; c++) list.push({ r: k.rect.r1 + r, c: k.rect.c1 + c, cell: undefined });
        for (let y = 0; y < nh * h; y++) for (let x = 0; x < nw * w; x++) {
          const sr = k.rect.r1 + (y % h), sc = k.rect.c1 + (x % w), q = src.rows[sr]?.[sc];
          list.push({ r: sel.r1 + y, c: sel.c1 + x, cell: q && (q.f != null && !k.cut ? { ...q, arr: undefined, f: shiftFormula(q.f, sel.r1 + y - sr, sel.c1 + x - sc) } : q) });
        }
        h *= nh; w *= nw;
        if (k.cut) clip.current = null;
      } else {
        const t = parseTsv(text);
        h = t.length; w = Math.max(...t.map((r) => r.length));
        const one = h === 1 && w === 1, R = one ? Math.min(sel.r2 - sel.r1 + 1, 5000) : h, C = one ? Math.min(sel.c2 - sel.c1 + 1, 500) : w;
        for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
          const m = makeCell(t[one ? 0 : r]?.[one ? 0 : c] ?? '', sheet.rows[sel.r1 + r]?.[sel.c1 + c], b.styles);
          if (m.nf && m.cell) { let i; [b, i] = styleIndex(b, { ...b.styles[m.cell.s ?? 0], nf: m.nf }); m.cell.s = i; }
          list.push({ r: sel.r1 + r, c: sel.c1 + c, cell: m.cell });
        }
        h = R; w = C;
      }
      commit(setSheet(b, si, setCells(sheet, list)));
      setAnchor({ r: sel.r1, c: sel.c1 }); setHead({ r: sel.r1 + h - 1, c: sel.c1 + w - 1 });
    };
    document.addEventListener('copy', c1); document.addEventListener('cut', c2); document.addEventListener('paste', paste);
    return () => { document.removeEventListener('copy', c1); document.removeEventListener('cut', c2); document.removeEventListener('paste', paste); };
  }, [book, si, sel, sheet, calc, commit, u, chartId]);

  /** Drag-fill: continue number series, repeat everything else, shift formulas. */
  const fill = (from: Rect, to: Rect, down = false) => {
    if (down) { if (from.r1 === from.r2) return; from = { ...from, r2: from.r1 }; }
    const list: { r: number; c: number; cell: Cell | undefined }[] = [], vert = to.r2 > from.r2 || to.r1 < from.r1;
    const n = vert ? from.r2 - from.r1 + 1 : from.c2 - from.c1 + 1;
    for (let line = vert ? from.c1 : from.r1; line <= (vert ? from.c2 : from.r2); line++) {
      const src = Array.from({ length: n }, (_, i) => (vert ? sheet.rows[from.r1 + i]?.[line] : sheet.rows[line]?.[from.c1 + i]));
      const vals = src.map((x) => (x?.f == null && typeof x?.v === 'number' ? x.v : null)), stepBy = n > 1 && vals.every((v) => v != null) && vals.every((v, i) => !i || Math.abs(v! - vals[i - 1]! - (vals[1]! - vals[0]!)) < 1e-9) ? vals[1]! - vals[0]! : null;
      const a = vert ? to.r1 : to.c1, z = vert ? to.r2 : to.c2, base = vert ? from.r1 : from.c1;
      for (let i = a; i <= z; i++) {
        const off = i - base;
        if (off >= 0 && off < n) continue;
        const k = ((off % n) + n) % n, x = src[k];
        let cell: Cell | undefined = x && { ...x, ss: x.ss, arr: undefined };
        if (cell?.f != null) cell.f = shiftFormula(cell.f, vert ? off - k : 0, vert ? 0 : off - k);
        else if (cell && stepBy != null) cell = { ...cell, v: +(vals[0]! + stepBy * off).toPrecision(14) };
        list.push(vert ? { r: i, c: line, cell } : { r: line, c: i, cell });
      }
    }
    if (list.length) commit(setSheet(book, si, setCells(sheet, list)));
  };

  /* ---- pointer ---- */
  const at = (e: { clientX: number; clientY: number }): Pos => { const g = grid.current!, b = g.getBoundingClientRect(); return { r: find(Y, e.clientY - b.top - HEAD_H + g.scrollTop), c: find(X, e.clientX - b.left - HEAD_W + g.scrollLeft) }; };
  const track = (e: React.PointerEvent, move: (e: PointerEvent) => void, up?: (e: PointerEvent) => void) => {
    const m = (x: PointerEvent) => { if (x.pointerId === e.pointerId) move(x); };
    const z = (x: PointerEvent) => { if (x.pointerId !== e.pointerId) return; removeEventListener('pointermove', m); removeEventListener('pointerup', z); removeEventListener('pointercancel', z); up?.(x); };
    addEventListener('pointermove', m); addEventListener('pointerup', z); addEventListener('pointercancel', z);
  };
  const inFormula = edit?.text[0] === '=' && /[=(,;:+\-*/^&<>]\s*$/.test(edit.text);
  const down = (e: React.PointerEvent) => {
    if (e.button || (e.target as HTMLElement).closest('.ce, .handle, .chart-box')) return;
    setChart(null);
    const p = at(e);
    if (inFormula) { // point at cells while typing a formula
      e.preventDefault();
      const base = edit!.text, set = (q: Rect) => setEdit({ ...edit!, text: base + a1(q.r1, q.c1) + (q.r1 !== q.r2 || q.c1 !== q.c2 ? ':' + a1(q.r2, q.c2) : '') });
      set(norm(p, p));
      if (e.pointerType === 'mouse') track(e, (x) => set(norm(p, at(x))));
      return;
    }
    if (e.pointerType !== 'mouse') return; // touch scrolls; taps arrive as clicks
    e.preventDefault();
    finish();
    grid.current!.focus({ preventScroll: true });
    if (e.shiftKey) return setHead(p);
    setAnchor(p); setHead(p);
    track(e, (x) => { const q = at(x); setHead(q); reveal(q); });
  };
  const lastTap = useRef({ t: 0, r: -1, c: -1 });
  const tap = (e: React.MouseEvent) => {
    if ((e.nativeEvent as PointerEvent).pointerType === 'mouse' || (e.target as HTMLElement).closest('.ce, .handle, .chart-box') || inFormula) return;
    const p = at(e), l = lastTap.current, twice = Date.now() - l.t < 450 && l.r === p.r && l.c === p.c;
    lastTap.current = { t: Date.now(), ...p };
    if (twice) return begin();
    finish(); setAnchor(p); setHead(p);
  };
  const handle = (e: React.PointerEvent) => {
    e.preventDefault(); e.stopPropagation();
    // Mouse: fill. Touch: stretch the selection, since a finger drag on the grid scrolls.
    if (e.pointerType !== 'mouse') return track(e, (x) => setHead(at(x)));
    let to: Rect = sel;
    track(e, (x) => {
      const p = at(x), dy = p.r > sel.r2 ? p.r - sel.r2 : p.r < sel.r1 ? p.r - sel.r1 : 0, dx = p.c > sel.c2 ? p.c - sel.c2 : p.c < sel.c1 ? p.c - sel.c1 : 0;
      to = Math.abs(dy) >= Math.abs(dx) ? { ...sel, r1: Math.min(sel.r1, p.r), r2: Math.max(sel.r2, p.r) } : { ...sel, c1: Math.min(sel.c1, p.c), c2: Math.max(sel.c2, p.c) };
      if (!dx && !dy) to = sel;
      setFillTo(to);
    }, () => { setFillTo(null); if (to !== sel) { fill(sel, to); setAnchor({ r: to.r1, c: to.c1 }); setHead({ r: to.r2, c: to.c2 }); } });
  };
  const pickHead = (axis: 'r' | 'c', e: React.PointerEvent) => {
    if (e.button) return;
    const i = at(e)[axis], end = axis === 'r' ? { r: i, c: MAXC - 1 } : { r: MAXR - 1, c: i };
    finish();
    grid.current!.focus({ preventScroll: true });
    if (e.shiftKey) return setHead(end);
    setAnchor(axis === 'r' ? { r: i, c: 0 } : { r: 0, c: i }); setHead(end);
    if (e.pointerType === 'mouse') track(e, (x) => { const k = at(x)[axis]; setHead(axis === 'r' ? { r: k, c: MAXC - 1 } : { r: MAXR - 1, c: k }); });
  };
  const resize = (axis: 'r' | 'c', i: number, e: React.PointerEvent) => {
    e.preventDefault(); e.stopPropagation();
    const start = axis === 'r' ? e.clientY : e.clientX, from = axis === 'r' ? Y[i + 1] - Y[i] : X[i + 1] - X[i];
    let size = from;
    track(e, (x) => { size = Math.max(axis === 'r' ? 12 : 16, from + (axis === 'r' ? x.clientY : x.clientX) - start); setDrag({ axis, i, size }); }, () => { setDrag(null); if (size !== from) sizeLines(axis, i, size); });
  };
  const sizeLines = (axis: 'r' | 'c', i: number, size: number) => {
    const k = axis === 'r' ? 'rowH' : 'colW', full = axis === 'r' ? sel.c2 - sel.c1 >= MAXC - 1 : sel.r2 - sel.r1 >= MAXR - 1, a = axis === 'r' ? sel.r1 : sel.c1, z = axis === 'r' ? sel.r2 : sel.c2;
    const m = { ...sheet[k] };
    if (full && i >= a && i <= z) for (let j = a; j <= z; j++) m[j] = size; else m[i] = size;
    commit(setSheet(book, si, { ...sheet, [k]: m }));
  };
  const autoFit = (c: number) => {
    const cx = document.createElement('canvas').getContext('2d')!;
    let w = 20;
    for (const r in sheet.rows) { const x = sheet.rows[r][c]; if (!x) continue; const s = book.styles[x.s ?? 0]; cx.font = `${s?.b ? 'bold ' : ''}${s?.size ?? 11}pt ${fontStack(s?.font ?? 'Calibri')}`; w = Math.max(w, cx.measureText(format(x.f != null ? calc.get(si, +r, c) : x.v, s?.nf).text).width + 12); }
    sizeLines('c', c, Math.min(600, Math.ceil(w)));
  };

  /* ---- charts ---- */
  const words = (c: SheetChart) => (c.chart ? chartLabel(c.chart) : 'Chart');
  const putChart = (c: SheetChart) => commit(setSheet(book, si, { ...sheet, charts: sheet.charts!.map((x) => (x.id === c.id ? c : x)) }));
  const dropChart = () => { commit(setSheet(book, si, { ...sheet, charts: sheet.charts!.filter((x) => x.id !== chartId) })); setChart(null); };
  const addChart = async (type: ChartType) => {
    finish();
    // A block of selected cells, or the data around the current one.
    const q = sel.r1 === sel.r2 && sel.c1 === sel.c2 ? region(sheet, ar, ac) : { ...sel, r2: Math.min(sel.r2, Math.max(u.r, sel.r1)), c2: Math.min(sel.c2, Math.max(u.c, sel.c1)) };
    const chart = chartFromRange(type, book, calc, si, q);
    if (!chart) return void tell('No numbers to show yet', 'Type your labels and numbers into cells, select them, then add the chart.');
    // Beside the data if there's room on screen, otherwise below it.
    const room = view.w - HEAD_W, w = Math.min(480, Math.max(220, room - 24)), h = Math.round(w * 0.6), right = X[Math.min(q.c2 + 1, cols)] + 16, fits = right + w <= view.x + room;
    const c: SheetChart = { id: uid(), x: Math.round(fits ? right : Math.max(view.x + 8, 0)), y: Math.round(fits ? Math.max(Y[q.r1], view.y) + 4 : Y[Math.min(q.r2 + 1, rows)] + 12), w, h, chart };
    commit(setSheet(book, si, { ...sheet, charts: [...(sheet.charts ?? []), c] }));
    setChart(c.id);
    requestAnimationFrame(() => { const g = grid.current!; g.focus({ preventScroll: true }); if (c.y + h > g.scrollTop + g.clientHeight - HEAD_H) g.scrollTop = c.y + h - g.clientHeight + HEAD_H + 12; });
  };
  const changeChart = async (c: SheetChart) => {
    if (!c.chart) return;
    const q = chartRange(c.chart, book), was = q ? refOf(book.sheets[q.si].name, q.rect) : '';
    const chart = await editChart(resolveChart(c.chart, book, calc), 'Edit chart', { range: was, build: (type, text) => { const f = findRef(text, book, si); return f && chartFromRange(type, book, calc, f.si, f.rect); } });
    if (chart) putChart({ ...c, chart });
    grid.current?.focus({ preventScroll: true });
  };
  const chartTap = useRef({ t: 0, id: '' });
  const dragChart = (e: React.PointerEvent, c: SheetChart, h: string) => {
    if (e.button) return;
    e.stopPropagation();
    const mouse = e.pointerType === 'mouse', was = chartId === c.id;
    if (mouse || was) e.preventDefault();
    finish();
    grid.current!.focus({ preventScroll: true });
    const l = chartTap.current, twice = Date.now() - l.t < 450 && l.id === c.id;
    chartTap.current = { t: Date.now(), id: c.id };
    if (twice) { setChart(c.id); return void changeChart(c); }
    // On touch the first tap selects, so a swipe over a chart still scrolls the sheet.
    if (!mouse && !was) { const x = e.clientX, y = e.clientY; return track(e, () => {}, (z) => { if (z.type === 'pointerup' && Math.hypot(z.clientX - x, z.clientY - y) < 10) setChart(c.id); }); }
    setChart(c.id);
    const g = grid.current!, sx = e.clientX + g.scrollLeft, sy = e.clientY + g.scrollTop;
    let n = c;
    track(e, (m) => {
      const dx = m.clientX + g.scrollLeft - sx, dy = m.clientY + g.scrollTop - sy;
      if (n === c && Math.hypot(dx, dy) < 4) return;
      const L = h.includes('w'), T = h.includes('n');
      if (h === 'move') n = { ...c, x: Math.max(0, Math.round(c.x + dx)), y: Math.max(0, Math.round(c.y + dy)) };
      else { const w = Math.max(80, Math.round(c.w + (L ? -dx : h.includes('e') ? dx : 0))), hh = Math.max(60, Math.round(c.h + (T ? -dy : h.includes('s') ? dy : 0))); n = { ...c, w, h: hh, x: L ? Math.max(0, c.x + c.w - w) : c.x, y: T ? Math.max(0, c.y + c.h - hh) : c.y }; }
      setGhost(n);
    }, (m) => { setGhost(null); if (n !== c && m.type === 'pointerup') { chartTap.current.t = 0; putChart(n); } });
  };

  /* ---- sheet actions ---- */
  const nRows = Math.min(sel.r2 - sel.r1 + 1, 1000), nCols = Math.min(sel.c2 - sel.c1 + 1, 100);
  const shift = (axis: 'r' | 'c', i: number, n: number) => commit(shiftLines(book, si, axis, i, n));
  const merge = () => {
    const inside = sheet.merges.filter((m) => m.r1 >= sel.r1 && m.r2 <= sel.r2 && m.c1 >= sel.c1 && m.c2 <= sel.c2);
    if (inside.length) return commit(setSheet(book, si, { ...sheet, merges: sheet.merges.filter((m) => !inside.includes(m)) }));
    if (sel.r1 === sel.r2 && sel.c1 === sel.c2) return;
    if (sel.r2 - sel.r1 > 5000 || sel.c2 - sel.c1 > 500) return;
    const drop: { r: number; c: number; cell: Cell | undefined }[] = [];
    for (let r = sel.r1; r <= sel.r2; r++) for (let c = sel.c1; c <= sel.c2; c++) if (r !== sel.r1 || c !== sel.c1) { const s = sheet.rows[r]?.[c]?.s; if (sheet.rows[r]?.[c]) drop.push({ r, c, cell: s ? { s } : undefined }); }
    commit(setSheet(book, si, { ...setCells(sheet, drop), merges: [...sheet.merges, { ...sel }] }));
  };
  const sort = (dir: 1 | -1) => {
    // One cell selected: sort the block of data around it by that column, leaving a text heading in place.
    let a = sel;
    const by = ac;
    if (sel.r1 === sel.r2) { const has = (r: number) => Object.keys(sheet.rows[r] ?? {}).length > 0; let r1 = ar, r2 = ar; while (r1 > 0 && has(r1 - 1)) r1--; while (has(r2 + 1)) r2++; a = { r1, r2, c1: 0, c2: Math.max(u.c, 0) }; }
    a = { ...a, r2: Math.min(a.r2, u.r), c2: Math.min(a.c2, Math.max(u.c, 0)) };
    if (a.r2 <= a.r1 || sheet.merges.some((m) => m.r1 <= a.r2 && m.r2 >= a.r1 && m.c1 <= a.c2 && m.c2 >= a.c1)) return;
    const val = (r: number) => { const x = calc.get(si, r, by); return x instanceof FErr ? null : x; };
    if (typeof val(a.r1) === 'string' && typeof val(a.r1 + 1) !== 'string') a = { ...a, r1: a.r1 + 1 };
    const order = Array.from({ length: a.r2 - a.r1 + 1 }, (_, i) => a.r1 + i), rank = (v: unknown) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    order.sort((p, q) => { const x = val(p), y = val(q); if (x == null || y == null) return x == null ? (y == null ? 0 : 1) : -1; return (rank(x) - rank(y) || (typeof x === 'string' ? x.localeCompare(y as string, undefined, { numeric: true }) : +x - +(y as number))) * dir; });
    const list = order.flatMap((from, i) => Array.from({ length: a.c2 - a.c1 + 1 }, (_, k) => { const c = a.c1 + k, x = sheet.rows[from]?.[c], r = a.r1 + i; return { r, c, cell: x?.f != null ? { ...x, f: shiftFormula(x.f, r - from, 0) } : x }; }));
    commit(setSheet(book, si, setCells(sheet, list)));
  };
  const total = (fn: string) => {
    // Sum the numbers directly above, or to the left.
    const isNum = (r: number, c: number) => r >= 0 && c >= 0 && typeof calc.get(si, r, c) === 'number' && !!sheet.rows[r]?.[c];
    if (sel.r1 !== sel.r2 || sel.c1 !== sel.c2) { const r = sel.r2 + 1; const list = Array.from({ length: sel.c2 - sel.c1 + 1 }, (_, i) => ({ r, c: sel.c1 + i, cell: { ...sheet.rows[r]?.[sel.c1 + i], v: undefined, f: `${fn}(${a1(sel.r1, sel.c1 + i)}:${a1(sel.r2, sel.c1 + i)})` } as Cell })); if (sel.r2 < MAXR - 1 && list.length < 200) commit(setSheet(book, si, setCells(sheet, list))); return; }
    let r = ar, c = ac;
    while (isNum(r - 1, ac)) r--;
    if (r < ar) return setEdit({ text: `=${fn}(${a1(r, ac)}:${a1(ar - 1, ac)})`, at: 'cell' });
    while (isNum(ar, c - 1)) c--;
    setEdit({ text: c < ac ? `=${fn}(${a1(ar, c)}:${a1(ar, ac - 1)})` : `=${fn}(`, at: 'cell' });
  };
  const setBorders = (kind: 'all' | 'outer' | 'bottom' | 'none') => {
    const L: Border = { w: 'thin', c: '#000000' };
    const r2 = sel.r2 - sel.r1 > 5000 ? Math.max(u.r, sel.r1 + 100) : sel.r2, c2 = sel.c2 - sel.c1 > 500 ? Math.max(u.c, 26) : sel.c2;
    commit(applyStyle(book, si, sel, (s, r, c) => ({ ...s, border: kind === 'none' ? undefined : kind === 'all' ? { t: L, r: L, b: L, l: L } : (() => { const b = { ...s.border }; if (r === r2) b.b = L; if (kind === 'outer') { if (r === sel.r1) b.t = L; if (c === sel.c1) b.l = L; if (c === c2) b.r = L; } return Object.keys(b).length ? b : undefined; })() })));
  };

  const switchTo = (i: number) => { finish(); setChart(null); setSi(i); setAnchor({ r: 0, c: 0 }); setHead({ r: 0, c: 0 }); if (grid.current) grid.current.scrollTop = grid.current.scrollLeft = 0; };
  const unique = (base: string) => { let n = base, i = 2; while (book.sheets.some((s) => s.name.toLowerCase() === n.toLowerCase())) n = `${base.slice(0, 27)} ${i++}`; return n; };
  const addSheet = () => { finish(); let n = book.sheets.length + 1; while (book.sheets.some((s) => s.name === `Sheet${n}`)) n++; commit({ ...book, sheets: [...book.sheets, newSheet(`Sheet${n}`)] }, book.sheets.length); setAnchor({ r: 0, c: 0 }); setHead({ r: 0, c: 0 }); };
  const rename = async () => {
    const a = await ask({ title: 'Rename sheet', input: { value: sheet.name }, buttons: [{ label: 'Cancel', value: '' }, { label: 'Rename', value: 'ok', primary: true }] });
    const name = a.text.replace(/[\\/?*[\]:]/g, '').replace(/^'+|'+$/g, '').trim().slice(0, 31);
    if (a.value !== 'ok' || !name || name === sheet.name) return;
    const to = book.sheets.some((s, i) => i !== si && s.name.toLowerCase() === name.toLowerCase()) ? unique(name) : name;
    commit({ ...book, names: book.names && Object.fromEntries(Object.entries(book.names).map(([k, v]) => [k, renameInFormula(v, sheet.name, to)])), sheets: book.sheets.map((s, i) => {
      const rs: Sheet['rows'] = {};
      for (const r in s.rows) { rs[r] = s.rows[r]; for (const c in s.rows[r]) { const x = s.rows[r][c]; if (x.f?.includes('!')) { const f = renameInFormula(x.f, sheet.name, to); if (f !== x.f) rs[r] = { ...rs[r], [c]: { ...x, f } }; } } }
      return renameChartRefs({ ...s, rows: rs, name: i === si ? to : s.name }, sheet.name, to);
    }) });
  };
  const visible = book.sheets.filter((s) => !s.hidden).length;

  /* ---- function hints ---- */
  const word = edit?.text[0] === '=' ? /(?:^|[^A-Za-z0-9_.!$])([A-Za-z][A-Za-z0-9.]*)$/.exec(edit.text)?.[1].toUpperCase() : undefined;
  const hints = word && !parseA1(word) ? FUNCTION_NAMES.filter((f) => f.startsWith(word) && f !== word).sort((a, b) => a.length - b.length).slice(0, 6) : [];
  const complete = (f: string) => { const n = edit!.text.length - word!.length; setEdit({ ...edit!, text: edit!.text.slice(0, n) + f + '(' }); (edit!.at === 'cell' ? cellInput : bar).current?.focus(); };

  /* ---- drawing ---- */
  const r0 = Math.max(0, find(Y, view.y) - 3), r1 = Math.min(rows - 1, find(Y, view.y + view.h) + 3), c0 = Math.max(0, find(X, view.x) - 1), c1 = Math.min(cols - 1, find(X, view.x + view.w) + 1);
  const box = (q: Rect) => ({ left: X[Math.min(q.c1, cols)], top: Y[Math.min(q.r1, rows)], width: X[Math.min(q.c2 + 1, cols)] - X[Math.min(q.c1, cols)], height: Y[Math.min(q.r2 + 1, rows)] - Y[Math.min(q.r1, rows)] });
  const stats = useMemo(() => {
    if (sel.r1 === sel.r2 && sel.c1 === sel.c2) return null;
    let n = 0, sum = 0, any = 0;
    for (const r in sheet.rows) if (+r >= sel.r1 && +r <= sel.r2) for (const c in sheet.rows[r]) if (+c >= sel.c1 && +c <= sel.c2) { const v = calc.get(si, +r, +c); if (typeof v === 'number') { n++; sum += v; } if (v != null) any++; }
    return any ? { n, sum, any } : null;
  }, [sel, sheet, calc]);
  const f = (v: number) => format(+v.toPrecision(12)).text;
  const caret = edit && box(active ?? { r1: ar, c1: ac, r2: ar, c2: ac });
  const jump = (t: string) => { const q = parseRange(t.trim().toUpperCase()); if (q && q.r2 < MAXR && q.c2 < MAXC) { setExtra((e) => ({ r: Math.max(e.r, q.r2 + 50), c: Math.max(e.c, q.c2 + 10) })); setAnchor({ r: q.r1, c: q.c1 }); setHead({ r: q.r2, c: q.c2 }); requestAnimationFrame(() => { const g = grid.current!; g.scrollTop = Math.max(0, (q.r1 - 3) * DEF_H); g.focus({ preventScroll: true }); }); } };

  return (
    <>
      <nav className="tools" aria-label="Formatting">
        <Pop label="Font" text={style.font ?? 'Calibri'} className="wide font">{(close) => FONTS.map((x) => <Item key={x} style={{ fontFamily: `"${x}"` }} on={(style.font ?? 'Calibri') === x} onClick={() => { look({ font: x }); close(); }}>{x}</Item>)}</Pop>
        <Pop label="Text size" text={String(style.size ?? 11)} className="size">{(close) => SIZES.map((x) => <Item key={x} on={(style.size ?? 11) === x} onClick={() => { look({ size: x }); close(); }}>{x}</Item>)}</Pop>
        <Sep />
        <Btn icon={Bold} label="Bold" on={style.b} onClick={() => look({ b: !style.b })} />
        <Btn icon={Italic} label="Italic" on={style.i} onClick={() => look({ i: !style.i })} />
        <Btn icon={Underline} label="Underline" on={style.u} onClick={() => look({ u: !style.u })} />
        <Pop icon={Baseline} label="Text colour" swatch={style.color ?? 'currentColor'}>{(close) => <Colors value={style.color} none="Automatic" onPick={(c) => { look({ color: c ?? undefined }); close(); }} />}</Pop>
        <Pop icon={PaintBucket} label="Cell colour" swatch={style.bg ?? 'transparent'}>{(close) => <Colors value={style.bg} none="No colour" onPick={(c) => { look({ bg: c ?? undefined }); close(); }} />}</Pop>
        <Pop icon={Grid2x2} label="Borders">{(close) => ([['all', 'All borders'], ['outer', 'Outline'], ['bottom', 'Bottom line'], ['none', 'No borders']] as const).map(([k, n]) => <Item key={k} onClick={() => { setBorders(k); close(); }}>{n}</Item>)}</Pop>
        <Sep />
        <Btn icon={AlignLeft} label="Align left" on={style.align === 'left'} onClick={() => look({ align: style.align === 'left' ? undefined : 'left' })} />
        <Btn icon={AlignCenter} label="Align centre" on={style.align === 'center'} onClick={() => look({ align: style.align === 'center' ? undefined : 'center' })} />
        <Btn icon={AlignRight} label="Align right" on={style.align === 'right'} onClick={() => look({ align: style.align === 'right' ? undefined : 'right' })} />
        <Btn icon={WrapText} label="Wrap text" on={style.wrap} onClick={() => look({ wrap: !style.wrap })} />
        <Btn icon={TableCellsMerge} label="Merge or unmerge cells" on={!!active} onClick={merge} />
        <Sep />
        <Pop icon={Hash} label="Number format">{(close) => FORMATS.map(([n, nf]) => <Item key={n} on={style.nf === nf} onClick={() => { look({ nf }); close(); }}>{n} <small>{nf && nf !== '@' ? format(n === 'Percent' ? 0.1234 : n === 'Date' || n === 'Time' ? 46000.5 : 1234.5, nf).text : ''}</small></Item>)}</Pop>
        <Pop icon={Sigma} label="Functions">{(close) => ([['SUM', 'Sum'], ['AVERAGE', 'Average'], ['COUNT', 'Count'], ['MIN', 'Smallest'], ['MAX', 'Largest']] as const).map(([k, n]) => <Item key={k} onClick={() => { close(); total(k); }}>{n}</Item>)}</Pop>
        <Btn icon={ArrowDownAZ} label="Sort A to Z" onClick={() => sort(1)} />
        <Btn icon={ArrowUpAZ} label="Sort Z to A" onClick={() => sort(-1)} />
        <ChartPop onPick={addChart} />
        {picked && <>{picked.chart && <EditChartBtn onClick={() => changeChart(picked)} />}<Btn icon={Trash2} label="Delete chart" onClick={dropChart} /></>}
        <Pop icon={Rows3} label="Rows and columns">
          {(close) => { const go2 = (x: () => void) => () => { x(); close(); }; return (
            <>
              <Item icon={Plus} onClick={go2(() => shift('r', sel.r1, nRows))}>Row above</Item><Item icon={Plus} onClick={go2(() => shift('r', sel.r1 + nRows, nRows))}>Row below</Item>
              <Item icon={Plus} onClick={go2(() => shift('c', sel.c1, nCols))}>Column left</Item><Item icon={Plus} onClick={go2(() => shift('c', sel.c1 + nCols, nCols))}>Column right</Item>
              <Item icon={Trash2} danger onClick={go2(() => shift('r', sel.r1, -nRows))}>Delete {nRows > 1 ? `${nRows} rows` : 'row'}</Item>
              <Item icon={Trash2} danger onClick={go2(() => shift('c', sel.c1, -nCols))}>Delete {nCols > 1 ? `${nCols} columns` : 'column'}</Item>
            </>
          ); }}
        </Pop>
      </nav>
      <div className="fbar">
        <input className="ref" aria-label="Cell address" key={a1(ar, ac)} defaultValue={a1(ar, ac)} onFocus={(e) => e.target.select()} onKeyDown={(e) => { if (e.key === 'Enter') jump(e.currentTarget.value); }} />
        <input ref={bar} className="formula" aria-label="Cell contents" value={edit ? edit.text : editText(cell, style)} placeholder="Type a value or =formula" enterKeyHint="done" autoCapitalize="off" autoCorrect="off" spellCheck={false}
          onFocus={() => !edit && setEdit({ text: editText(cell, style), at: 'bar' })} onChange={(e) => setEdit({ text: e.target.value, at: 'bar' })} onKeyDown={editKey} />
        {edit && <><Btn icon={Close} label="Cancel" onClick={() => setEdit(null)} /><Btn icon={Check} label="Enter" onClick={() => finish()} /></>}
        {hints.length > 0 && <div className="hints">{hints.map((h) => <button key={h} type="button" onPointerDown={(e) => { e.preventDefault(); complete(h); }}>{h}</button>)}</div>}
      </div>
      <div ref={grid} className="grid-box" tabIndex={0} role="grid" aria-label={`${sheet.name}, cell ${a1(ar, ac)}`} aria-rowcount={rows} aria-colcount={cols} onKeyDown={key} onPointerDown={down} onClick={tap} onDoubleClick={(e) => { if (!(e.target as HTMLElement).closest('.ce, .colh, .rowh, .handle, .chart-box') && !edit) begin(); }}>
        <div className="canvas" style={{ width: X[cols] + HEAD_W, height: Y[rows] + HEAD_H }}>
          <button type="button" className="corner" style={{ width: HEAD_W, height: HEAD_H, marginBottom: -HEAD_H }} aria-label="Select all" onPointerDown={(e) => { e.preventDefault(); e.stopPropagation(); finish(); setAnchor({ r: 0, c: 0 }); setHead({ r: MAXR - 1, c: MAXC - 1 }); }} />
          <div className="colh" style={{ height: HEAD_H, width: X[cols] + HEAD_W }} onPointerDown={(e) => { e.stopPropagation(); pickHead('c', e); }} onClick={(e) => e.stopPropagation()}>
            {Array.from({ length: c1 - c0 + 1 }, (_, i) => c0 + i).map((c) => X[c + 1] > X[c] && (
              <div key={c} className={c >= sel.c1 && c <= sel.c2 ? 'on' : ''} style={{ left: X[c] + HEAD_W, width: X[c + 1] - X[c] }}>{colName(c)}<i onPointerDown={(e) => resize('c', c, e)} onDoubleClick={() => autoFit(c)} /></div>
            ))}
          </div>
          <div className="rowh" style={{ width: HEAD_W, height: Y[rows] }} onPointerDown={(e) => { e.stopPropagation(); pickHead('r', e); }} onClick={(e) => e.stopPropagation()}>
            {Array.from({ length: r1 - r0 + 1 }, (_, i) => r0 + i).map((r) => Y[r + 1] > Y[r] && (
              <div key={r} className={r >= sel.r1 && r <= sel.r2 ? 'on' : ''} style={{ top: Y[r], height: Y[r + 1] - Y[r] }}>{r + 1}<i onPointerDown={(e) => resize('r', r, e)} /></div>
            ))}
          </div>
          <div className="cells" style={{ left: HEAD_W, top: HEAD_H, width: X[cols], height: Y[rows] }}>
            <Cells book={book} si={si} calc={calc} X={X} Y={Y} r0={r0} r1={r1} c0={c0} c1={c1} />
            <div className="sel" style={box(sel)} />
            <div className="cur" style={box(active ?? { r1: ar, c1: ac, r2: ar, c2: ac })} />
            {fillTo && <div className="fillbox" style={box(fillTo)} />}
            {sheet.charts?.map((o) => { const c = ghost?.id === o.id ? ghost : o; return <ChartBox key={c.id} c={c} book={book} calc={calc} on={c.id === chartId} onDown={dragChart} />; })}
            {!edit && !picked && <div className="handle" style={{ left: Math.min(X[Math.min(sel.c2 + 1, cols)], X[cols]), top: Math.min(Y[Math.min(sel.r2 + 1, rows)], Y[rows]) }} onPointerDown={handle} />}
            {edit?.at === 'cell' && caret && (
              <textarea ref={cellInput} className="ce" aria-label={`Editing ${a1(ar, ac)}`} value={edit.text} rows={1} autoCapitalize="off" spellCheck={false}
                style={{ left: caret.left, top: caret.top, minWidth: caret.width + 1, minHeight: caret.height + 1, width: Math.min(480, Math.max(caret.width + 1, edit.text.split('\n').reduce((n, l) => Math.max(n, l.length), 0) * 8.2 + 16)), height: Math.max(caret.height + 1, edit.text.split('\n').length * 20 + 2) }}
                onChange={(e) => setEdit({ text: e.target.value, at: 'cell' })} onKeyDown={editKey} />
            )}
          </div>
        </div>
      </div>
      <footer className="tabs">
        <Btn icon={Plus} label="Add sheet" onClick={addSheet} />
        <div className="tablist" role="tablist">
          {book.sheets.map((s, i) => !s.hidden && <button key={s.id} type="button" role="tab" aria-selected={i === si} className={i === si ? 'on' : ''} onClick={() => i !== si && switchTo(i)} onDoubleClick={rename}>{s.name}</button>)}
        </div>
        <Pop label="Sheet options" text="Sheet">
          {(close) => (
            <>
              <Item onClick={() => { close(); rename(); }}>Rename</Item>
              <Item onClick={() => { close(); const { part: _p, ...copy } = sheet, name = unique(sheet.name.slice(0, 24) + ' copy'); commit({ ...book, sheets: [...book.sheets.slice(0, si + 1), renameChartRefs({ ...copy, id: newSheet().id, name, ...(copy.charts ? { charts: copy.charts.map(({ part: _q, was: _w, ...c }) => ({ ...c, id: uid() })) } : {}) }, sheet.name, name), ...book.sheets.slice(si + 1)] }, si + 1); }}>Duplicate</Item>
              <Item disabled={si === 0} onClick={() => { close(); const s = [...book.sheets]; [s[si - 1], s[si]] = [s[si], s[si - 1]]; commit({ ...book, sheets: s }, si - 1); }}>Move left</Item>
              <Item disabled={si === book.sheets.length - 1} onClick={() => { close(); const s = [...book.sheets]; [s[si + 1], s[si]] = [s[si], s[si + 1]]; commit({ ...book, sheets: s }, si + 1); }}>Move right</Item>
              {book.sheets.some((s) => s.hidden) && <Item onClick={() => { close(); commit({ ...book, sheets: book.sheets.map((s) => ({ ...s, hidden: undefined })) }); }}>Show hidden sheets</Item>}
              <Item danger icon={Trash2} disabled={visible < 2} onClick={() => { close(); const left = book.sheets.filter((_, i) => i !== si); let n = left.findIndex((s, i) => i >= si - 1 && !s.hidden); if (n < 0) n = left.findIndex((s) => !s.hidden); setAnchor({ r: 0, c: 0 }); setHead({ r: 0, c: 0 }); commit({ ...book, sheets: left }, n); }}>Delete</Item>
            </>
          )}
        </Pop>
        <span className="grow" />
        {stats && <span className="stats">{stats.n ? <>Sum <b>{f(stats.sum)}</b> Average <b>{f(stats.sum / stats.n)}</b> </> : null}Count <b>{stats.any}</b></span>}
      </footer>
    </>
  );
}

function ChartBox({ c, book, calc, on, onDown }: { c: SheetChart; book: SheetData; calc: Calc; on: boolean; onDown: (e: React.PointerEvent, c: SheetChart, h: string) => void }) {
  const svg = useMemo(() => c.chart && chartSvg(resolveChart(c.chart, book, calc), c.w, c.h), [c.chart, c.w, c.h, calc]);
  return (
    <div className={`chart-box ${on ? 'on' : ''}`} style={{ left: c.x, top: c.y, width: c.w, height: c.h }} onPointerDown={(e) => onDown(e, c, 'move')}>
      {svg ? <div dangerouslySetInnerHTML={{ __html: svg }} /> : <div className="raw-box">Chart (kept as it is in the file)</div>}
      {on && ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map((h) => <i key={h} className={'h ' + h} onPointerDown={(e) => onDown(e, c, h)} />)}
    </div>
  );
}
const Cells = memo(function Cells({ book, si, calc, X, Y, r0, r1, c0, c1 }: { book: SheetData; si: number; calc: Calc; X: Float64Array; Y: Float64Array; r0: number; r1: number; c0: number; c1: number }) {
  const s = book.sheets[si], out: React.ReactNode[] = [], hidden = new Set<string>();
  const paint = (r: number, c: number, r2: number, c2: number, m: boolean) => {
    const x = s.rows[r]?.[c];
    if (!x && !m) return;
    const v = x ? (x.f != null ? calc.get(si, r, c) : x.v) : null, st = book.styles[x?.s ?? 0], t = format(v, st?.nf);
    const w = X[Math.min(c2 + 1, X.length - 1)] - X[c], h = Y[Math.min(r2 + 1, Y.length - 1)] - Y[r];
    if (w <= 0 || h <= 0) return;
    let width = w, text = t.text;
    // Long text runs over empty neighbours; numbers that don't fit show ###.
    if (typeof v === 'string' && !st?.wrap && !m && (st?.align ?? 'left') === 'left' && text.length * 5 > w) for (let k = c + 1; k < X.length - 1 && k < c + 40 && !s.rows[r]?.[k]?.f && s.rows[r]?.[k]?.v == null && !hidden.has(`${r},${k}`); k++) width = X[k + 1] - X[c];
    else if (typeof v === 'number' && text.length * (st?.size ?? 11) * 0.62 > w + 6) text = '#'.repeat(Math.max(1, Math.floor(w / 9)));
    out.push(<div key={`${r},${c}`} className={`cell${m ? ' merged' : ''}${v instanceof FErr ? ' err' : ''}`} style={{ left: X[c], top: Y[r], width: w, height: h, ...cellCss(st, v, t.color) }}>{width > w ? <span style={{ width: width - 6 }}>{text}</span> : <span>{text}</span>}</div>);
  };
  for (const m of s.merges) if (m.r1 <= r1 && m.r2 >= r0 && m.c1 <= c1 && m.c2 >= c0) for (let r = Math.max(m.r1, r0); r <= Math.min(m.r2, r1); r++) for (let c = Math.max(m.c1, c0 - 40); c <= Math.min(m.c2, c1); c++) hidden.add(`${r},${c}`);
  // Start a little to the left so overflowing text from just off-screen still shows.
  for (let r = r0; r <= r1; r++) if (s.rows[r]) for (let c = Math.max(0, c0 - 12); c <= c1; c++) if (!hidden.has(`${r},${c}`)) paint(r, c, r, c, false);
  for (const m of s.merges) if (m.r1 <= r1 && m.r2 >= r0 && m.c1 <= c1 && m.c2 >= c0) paint(m.r1, m.c1, m.r2, m.c2, true);
  const lines: React.CSSProperties = { left: X[c0], top: Y[r0], width: X[c1 + 1] - X[c0], height: Y[r1 + 1] - Y[r0] };
  return (
    <>
      <svg className="lines" style={lines} aria-hidden="true">
        <path d={Array.from({ length: c1 - c0 + 1 }, (_, i) => `M${X[c0 + i + 1] - X[c0] - 0.5} 0V${lines.height}`).join('') + Array.from({ length: r1 - r0 + 1 }, (_, i) => `M0 ${Y[r0 + i + 1] - Y[r0] - 0.5}H${lines.width}`).join('')} />
      </svg>
      {out}
    </>
  );
});
function closeParens(f: string): string {
  const t = f.replace(/"[^"]*"/g, ''), n = (t.match(/\(/g)?.length ?? 0) - (t.match(/\)/g)?.length ?? 0);
  return n > 0 ? f + ')'.repeat(n) : f;
}
