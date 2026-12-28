import { AlignCenter, AlignLeft, AlignRight, ArrowDownAZ, ArrowDownToLine, ArrowUpToLine, ChevronDown, ClipboardPaste, DecimalsArrowLeft, DecimalsArrowRight, Ellipsis, Eraser, EyeOff, Eye, FoldVertical, Highlighter, ListChecks, ListFilter, MessageSquare, MoveHorizontal, Paintbrush, Search, Snowflake, Strikethrough, TableProperties, Tag, CopyMinus, ArrowUpAZ, Baseline, Bold, Check, Grid2x2, Hash, Italic, PaintBucket, Plus, Rows3, Sigma, TableCellsMerge, Trash2, Underline, WrapText, X as Close } from 'lucide-react';
import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { sheetIndex, type EditorProps } from '../app/App';
import { FindBar, matcher } from '../app/FindBar';
import { FontPop } from '../app/FontsDialog';
import { ask, Btn, Colors, Item, Pop, Sep, SIZES, tell } from '../app/ui';
import { ChartPop, EditChartBtn, editChart } from '../chart/ChartDialog';
import { chartFromRange, chartLabel, chartRange, findRef, refOf, region, renameChartRefs, resolveChart } from '../chart/model';
import { chartSvg } from '../chart/svg';
import { fontStack } from '../formats/rich';
import { newSheet, uid, type Border, type Cell, type CellStyle, type ChartType, type Sheet, type SheetChart, type SheetData } from '../types';
import { a1, Calc, colName, editText, format, FErr, FUNCTION_NAMES, isDateFmt, makeCell, MAXC, MAXR, parseA1, parseRange, renameInFormula, shiftFormula } from './formula';
import { askLimit, askNames, askPivot, askRules } from './dialogs';
import { applyStyle, cover, dedupe, DEF_H, DEF_W, norm, pivot, parseTsv, setCells, setSheet, shiftLines, sortRows, hits, styleIndex, used, without, type Rect } from './ops';
import { choices, filterFor, filteredOut, rangeText, refuse, Rules, shown, validAt } from './rules';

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
const FORMATS: [string, string | undefined][] = [['Automatic', undefined], ['Number', '#,##0.00'], ['Whole number', '#,##0'], ['Currency', '"$"#,##0.00'], ['Percent', '0.00%'], ['Date', 'yyyy-mm-dd'], ['Long date', 'd mmmm yyyy'], ['Time', 'h:mm AM/PM'], ['Date and time', 'yyyy-mm-dd h:mm'], ['Duration', '[h]:mm:ss'], ['Fraction', '# ?/?'], ['Scientific', '0.00E+00'], ['Accounting', '#,##0.00;[Red](#,##0.00)'], ['Plain text', '@']];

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
  const [finding, setFinding] = useState(false), [found, setFound] = useState<{ list: Pos[]; at: number; re: RegExp | null }>({ list: [], at: -1, re: null });
  const [brush, setBrush] = useState<number | null>(null), [tip, setTip] = useState<Pos | null>(null);
  const undo = useRef<{ b: SheetData; si: number }[]>([]), redo = useRef<{ b: SheetData; si: number }[]>([]);
  const grid = useRef<HTMLDivElement>(null), cellInput = useRef<HTMLTextAreaElement>(null), bar = useRef<HTMLInputElement>(null);
  const clip = useRef<{ text: string; book: SheetData; si: number; rect: Rect; cut: boolean } | null>(null);
  const sheet = book.sheets[si] ?? book.sheets[0];
  sheetIndex.current = si;

  const calc = useMemo(() => new Calc(book), [book]);
  const u = useMemo(() => used(sheet), [sheet]);
  const out = useMemo(() => filteredOut(book, calc, si), [book, calc, si]), rules = useMemo(() => new Rules(book, calc, si), [book, calc, si]);
  const heights = useMemo(() => { if (!out.size) return sheet.rowH; const h = { ...sheet.rowH }; for (const r of out) h[r] = 0; return h; }, [sheet.rowH, out]);
  const picked = sheet.charts?.find((c) => c.id === chartId);
  const far = (k: 'x' | 'y', s: 'w' | 'h', def: number) => Math.ceil(Math.max(0, ...(sheet.charts ?? []).map((c) => c[k] + c[s])) / def) + 4;
  const rows = Math.min(MAXR, Math.max(u.r + 30, far('y', 'h', DEF_H), extra.r, head.r + 5)), cols = Math.min(MAXC, Math.max(u.c + 5, far('x', 'w', DEF_W), extra.c, head.c + 3));
  const rh = drag?.axis === 'r' ? { ...heights, [drag.i]: drag.size } : heights, cw = drag?.axis === 'c' ? { ...sheet.colW, [drag.i]: drag.size } : sheet.colW;
  const Y = useMemo(() => layout(rows, rh, DEF_H), [rows, heights, drag]), X = useMemo(() => layout(cols, cw, DEF_W), [cols, sheet.colW, drag]);
  // Frozen rows and columns, unless they would fill the screen of a phone.
  const fz = sheet.freeze, fr = fz && Y[Math.min(fz.r, rows)] < (view.h - HEAD_H) * 0.7 ? Math.min(fz.r, rows) : 0, fc = fz && X[Math.min(fz.c, cols)] < (view.w - HEAD_W) * 0.7 ? Math.min(fz.c, cols) : 0;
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
    if (p.c < fc) { /* always in view */ } else if (x1 < g.scrollLeft + X[fc]) g.scrollLeft = x1 - X[fc]; else if (x2 > g.scrollLeft + g.clientWidth - HEAD_W) g.scrollLeft = x2 - g.clientWidth + HEAD_W + 2;
    if (p.r < fr) { /* always in view */ } else if (y1 < g.scrollTop + Y[fr]) g.scrollTop = y1 - Y[fr]; else if (y2 > g.scrollTop + g.clientHeight - HEAD_H) g.scrollTop = y2 - g.clientHeight + HEAD_H + 2;
  };
  const go = (p: Pos, extend = false) => {
    setChart(null);
    p = { r: Math.max(0, Math.min(MAXR - 1, p.r)), c: Math.max(0, Math.min(MAXC - 1, p.c)) };
    if (!extend) setAnchor(p);
    setHead(p); reveal(p);
  };
  const begin = (text?: string, at: 'cell' | 'bar' = 'cell') => setEdit({ text: text ?? editText(cell, style), at });
  /** Put typed text into the active cell, or into the whole selection with Ctrl+Enter. */
  const finish = (move?: Pos, all = false): boolean => {
    if (!edit) return true;
    let b = book;
    const list: { r: number; c: number; cell: Cell | undefined }[] = [], area = all ? sel : { r1: ar, c1: ac, r2: ar, c2: ac };
    if (all || edit.text !== editText(cell, style)) {
      for (let r = area.r1; r <= area.r2; r++) for (let c = area.c1; c <= area.c2; c++) {
        const m = makeCell(edit.text, sheet.rows[r]?.[c], book.styles);
        if (m.cell?.f != null) { m.cell.f = closeParens(m.cell.f); if (r !== ar || c !== ac) m.cell.f = shiftFormula(m.cell.f, r - ar, c - ac); }
        const no = m.cell?.f == null && refuse(book, calc, si, r, c, m.cell?.v ?? null);
        if (no) {
          const kept = edit;
          setEdit(null);
          ask({ title: 'That can’t go here', body: no, buttons: [{ label: 'Cancel', value: '' }, { label: 'Try again', value: 'ok', primary: true }] }).then((x) => { if (x.value !== 'ok') return grid.current?.focus({ preventScroll: true }); setAnchor({ r: ar, c: ac }); setHead({ r: ar, c: ac }); setEdit({ ...kept, caret: undefined }); });
          return false;
        }
        if (m.nf && m.cell) { let i; [b, i] = styleIndex(b, { ...b.styles[m.cell.s ?? 0], nf: m.nf }); m.cell.s = i; }
        list.push({ r, c, cell: m.cell });
      }
      commit(setSheet(b, si, setCells(sheet, list)));
    }
    setEdit(null);
    if (move) go(move);
    return true;
  };
  const clear = () => {
    const list: { r: number; c: number; cell: Cell | undefined }[] = [];
    for (const r in sheet.rows) if (+r >= sel.r1 && +r <= sel.r2) for (const c in sheet.rows[r]) if (+c >= sel.c1 && +c <= sel.c2 && !out.has(+r)) list.push({ r: +r, c: +c, cell: emptied(sheet.rows[r][c]) });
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
      while (heights[p.r] === 0 && dr) p.r += dr;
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
      case 'Escape': clip.current = null; setBrush(null); return;
    }
    if (ctrl && !e.altKey) {
      const k = e.key.toLowerCase();
      if (k === 'v' && e.shiftKey) { valuesOnly.current = true; setTimeout(() => (valuesOnly.current = false), 500); return; }
      const act = { f: () => setFinding(true), h: () => setFinding(true), b: () => look({ b: !style.b }), i: () => look({ i: !style.i }), u: () => look({ u: !style.u }), z: () => (e.shiftKey ? travel(redo, undo) : travel(undo, redo)), y: () => travel(redo, undo), a: () => { setAnchor({ r: 0, c: 0 }); setHead({ r: Math.max(0, u.r), c: Math.max(0, u.c) }); }, d: () => fill(sel, { ...sel, r1: sel.r1 }, true) }[k];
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
  const valuesOnly = useRef(false);
  /** Put the copied block at the selection: all of it, or only part of what it holds. */
  const place = (k: NonNullable<typeof clip.current>, how: 'all' | 'values' | 'look' | 'turn' = 'all') => {
    const src = k.book.sheets[k.si], turn = how === 'turn', old = how === 'values' ? new Calc(k.book) : null, list: { r: number; c: number; cell: Cell | undefined }[] = [];
    // Rows a filter hides are not copied.
    const hid = k.cut ? null : filteredOut(k.book, new Calc(k.book), k.si), from = Array.from({ length: k.rect.r2 - k.rect.r1 + 1 }, (_, i) => k.rect.r1 + i).filter((r) => !hid?.has(r));
    const H = from.length, W = k.rect.c2 - k.rect.c1 + 1, h = turn ? W : H, w = turn ? H : W, cut = k.cut && how === 'all';
    // Repeat the copied block to fill a larger selection.
    const nh = cut ? 1 : Math.max(1, Math.floor((sel.r2 - sel.r1 + 1) / h)), nw = cut ? 1 : Math.max(1, Math.floor((sel.c2 - sel.c1 + 1) / w));
    if (nh * nw * h * w > 500000) return;
    if (cut && k.si === si) for (let r = 0; r < h; r++) for (let c = 0; c < w; c++) list.push({ r: k.rect.r1 + r, c: k.rect.c1 + c, cell: undefined });
    for (let y = 0; y < nh * h; y++) for (let x = 0; x < nw * w; x++) {
      const sr = from[turn ? x % H : y % H], sc = k.rect.c1 + (turn ? y % W : x % W), q = src.rows[sr]?.[sc], r = sel.r1 + y, c = sel.c1 + x, here = sheet.rows[r]?.[c];
      let cell: Cell | undefined = q && (q.f != null && !cut ? { ...q, arr: undefined, f: shiftFormula(q.f, r - sr, c - sc) } : q);
      if (how === 'values') { const v = q?.f != null ? old!.get(k.si, sr, sc) : q?.v; cell = { ...(here?.s ? { s: here.s } : {}), ...(here?.n ? { n: here.n } : {}), v: v instanceof FErr ? v.code : v }; }
      if (how === 'look') { const { s: _s, ...rest } = here ?? {}; cell = { ...rest, ...(q?.s ? { s: q.s } : {}) }; }
      list.push({ r, c, cell });
    }
    if (cut) clip.current = null;
    commit(setSheet(book, si, setCells(sheet, list)));
    setAnchor({ r: sel.r1, c: sel.c1 }); setHead({ r: sel.r1 + nh * h - 1, c: sel.c1 + nw * w - 1 });
  };
  useEffect(() => {
    const on = () => document.activeElement === grid.current;
    const show = (r: number, c: number) => { const x = sheet.rows[r]?.[c]; return x ? format(x.f != null ? calc.get(si, r, c) : x.v, book.styles[x.s ?? 0]?.nf).text : ''; };
    const copy = (e: ClipboardEvent, cut: boolean) => {
      if (!on()) return;
      e.preventDefault();
      if (picked) { copiedChart = picked; clip.current = null; e.clipboardData!.setData('text/plain', words(picked)); if (cut) dropChart(); return; }
      const r2 = Math.min(sel.r2, Math.max(u.r, sel.r1)), c2 = Math.min(sel.c2, Math.max(u.c, sel.c1)), lines: string[] = [];
      for (let r = sel.r1; r <= r2; r++) { if (out.has(r)) continue; const l: string[] = []; for (let c = sel.c1; c <= c2; c++) { const t = show(r, c); l.push(/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t); } lines.push(l.join('\t')); }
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
      let b = book;
      if (k && k.text === text) {
        return place(k, valuesOnly.current ? 'values' : 'all');
      } else {
        const t = parseTsv(text), h = t.length, w = Math.max(...t.map((r) => r.length));
        const one = h === 1 && w === 1, R = one ? Math.min(sel.r2 - sel.r1 + 1, 5000) : h, C = one ? Math.min(sel.c2 - sel.c1 + 1, 500) : w;
        for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
          const m = makeCell(t[one ? 0 : r]?.[one ? 0 : c] ?? '', sheet.rows[sel.r1 + r]?.[sel.c1 + c], b.styles);
          if (m.nf && m.cell) { let i; [b, i] = styleIndex(b, { ...b.styles[m.cell.s ?? 0], nf: m.nf }); m.cell.s = i; }
          list.push({ r: sel.r1 + r, c: sel.c1 + c, cell: m.cell });
        }
        commit(setSheet(b, si, setCells(sheet, list)));
        setAnchor({ r: sel.r1, c: sel.c1 }); setHead({ r: sel.r1 + R - 1, c: sel.c1 + C - 1 });
      }
    };
    document.addEventListener('copy', c1); document.addEventListener('cut', c2); document.addEventListener('paste', paste);
    return () => { document.removeEventListener('copy', c1); document.removeEventListener('cut', c2); document.removeEventListener('paste', paste); };
  }, [book, si, sel, sheet, calc, commit, u, chartId, out]);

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
  const at = (e: { clientX: number; clientY: number }): Pos => { const g = grid.current!, b = g.getBoundingClientRect(); const y = e.clientY - b.top - HEAD_H, x = e.clientX - b.left - HEAD_W; return { r: find(Y, y < Y[fr] ? y : y + g.scrollTop), c: find(X, x < X[fc] ? x : x + g.scrollLeft) }; };
  /** Give the cells just selected the copied look. */
  const paintOver = (q: Rect) => { if (brush == null) return; setBrush(null); commit(applyStyle(book, si, cover(sheet, q), () => book.styles[brush] ?? {})); };
  const OWN = '.ce, .handle, .chart-box, .fbtn, .panel, .note';
  const track = (e: React.PointerEvent, move: (e: PointerEvent) => void, up?: (e: PointerEvent) => void) => {
    const m = (x: PointerEvent) => { if (x.pointerId === e.pointerId) move(x); };
    const z = (x: PointerEvent) => { if (x.pointerId !== e.pointerId) return; removeEventListener('pointermove', m); removeEventListener('pointerup', z); removeEventListener('pointercancel', z); up?.(x); };
    addEventListener('pointermove', m); addEventListener('pointerup', z); addEventListener('pointercancel', z);
  };
  const inFormula = edit?.text[0] === '=' && /[=(,;:+\-*/^&<>]\s*$/.test(edit.text);
  const down = (e: React.PointerEvent) => {
    if (e.button || (e.target as HTMLElement).closest(OWN)) return;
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
    if (!finish()) return;
    grid.current!.focus({ preventScroll: true });
    if (e.shiftKey) return setHead(p);
    setAnchor(p); setHead(p);
    let q = p;
    track(e, (x) => { q = at(x); setHead(q); reveal(q); }, () => paintOver(norm(p, q)));
  };
  const lastTap = useRef({ t: 0, r: -1, c: -1 });
  const tap = (e: React.MouseEvent) => {
    if ((e.nativeEvent as PointerEvent).pointerType === 'mouse' || (e.target as HTMLElement).closest(OWN) || inFormula) return;
    const p = at(e), l = lastTap.current, twice = Date.now() - l.t < 450 && l.r === p.r && l.c === p.c;
    lastTap.current = { t: Date.now(), ...p };
    if (twice) return begin();
    if (!finish()) return;
    setAnchor(p); setHead(p); paintOver(norm(p, p));
  };
  const hover = (e: React.PointerEvent) => { if (e.pointerType !== 'mouse' || e.buttons) return; const p = at(e), n = sheet.rows[p.r]?.[p.c]?.n && !(e.target as HTMLElement).closest('.colh, .rowh') ? p : null; if (n?.r !== tip?.r || n?.c !== tip?.c) setTip(n); };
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
  const autoFit = (from: number, to = from) => {
    const cx = document.createElement('canvas').getContext('2d')!, m = { ...sheet.colW };
    for (let c = from; c <= to; c++) {
    let w = 20;
    for (const r in sheet.rows) { const x = sheet.rows[r][c]; if (!x) continue; const s = book.styles[x.s ?? 0]; cx.font = `${s?.b ? 'bold ' : ''}${s?.size ?? 11}pt ${fontStack(s?.font ?? 'Calibri')}`; w = Math.max(w, cx.measureText(format(x.f != null ? calc.get(si, +r, c) : x.v, s?.nf).text).width + 12); }
    m[c] = Math.min(600, Math.ceil(w) + (sheet.filter && c >= sheet.filter.c1 && c <= sheet.filter.c2 ? 20 : 0));
    }
    commit(setSheet(book, si, { ...sheet, colW: m }));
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
    for (let r = sel.r1; r <= sel.r2; r++) for (let c = sel.c1; c <= sel.c2; c++) if (r !== sel.r1 || c !== sel.c1) if (sheet.rows[r]?.[c]) drop.push({ r, c, cell: emptied(sheet.rows[r][c]) });
    commit(setSheet(book, si, { ...setCells(sheet, drop), merges: [...sheet.merges, { ...sel }] }));
  };
  const sort = (dir: 1 | -1, by = ac) => {
    // One cell selected: sort the block of data around it by that column, leaving a text heading in place.
    let a = sel;
    const fl = sheet.filter, listed = !!fl && by >= fl.c1 && by <= fl.c2 && ar >= fl.r1 && ar <= fl.r2 && sel.r1 === sel.r2;
    if (listed) a = { ...fl, r1: fl.r1 + 1 };
    else if (sel.r1 === sel.r2) { const has = (r: number) => Object.keys(sheet.rows[r] ?? {}).length > 0; let r1 = ar, r2 = ar; while (r1 > 0 && has(r1 - 1)) r1--; while (has(r2 + 1)) r2++; a = { r1, r2, c1: 0, c2: Math.max(u.c, 0) }; }
    a = { ...a, r2: Math.min(a.r2, u.r), c2: Math.min(a.c2, Math.max(u.c, 0)) };
    if (a.r2 <= a.r1 || sheet.merges.some((m) => m.r1 <= a.r2 && m.r2 >= a.r1 && m.c1 <= a.c2 && m.c2 >= a.c1)) return;
    const val = (r: number) => { const x = calc.get(si, r, by); return x instanceof FErr ? null : x; };
    if (!listed && typeof val(a.r1) === 'string' && typeof val(a.r1 + 1) !== 'string') a = { ...a, r1: a.r1 + 1 };
    commit(sortRows(book, si, a, val, dir));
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

  /* ---- data tools ---- */
  /** The selected block, or the table around one selected cell, without empty edges. */
  const table = (): Rect => { const q = sel.r1 === sel.r2 && sel.c1 === sel.c2 ? region(sheet, ar, ac) : sel; return { ...q, r2: Math.max(q.r1, Math.min(q.r2, u.r)), c2: Math.max(q.c1, Math.min(q.c2, u.c)) }; };
  const put = (p: Partial<Sheet>) => commit(setSheet(book, si, { ...sheet, ...p }));
  const words2 = (r: number, c: number) => shown(book, calc, si, r, c);
  const toggleFilter = () => {
    if (sheet.filter) return put({ filter: undefined });
    const q = table();
    if (q.r2 <= q.r1) return void tell('Nothing to filter yet', 'Click a cell in a table that has a row of headings, then try again.');
    put({ filter: { ...q, cols: {} } });
  };
  const editRules = async () => { const q = { ...sel }, l = await askRules(sheet.conds ?? [], q); if (l) put({ conds: l.length ? l : undefined }); };
  const editLimit = async () => {
    const now = validAt(sheet, ar, ac), v = await askLimit(now, sel);
    if (!v) return;
    // Cut the selection out of older limits, so each cell has one at most.
    const rest = (sheet.valids ?? []).flatMap((o) => { const at = o.at.flatMap((q) => (hits(q, sel) ? without(q, sel) : [q])); return at.length ? [{ ...o, at }] : []; }), l = v === 'none' ? rest : [...rest, v];
    put({ valids: l.length ? l : undefined });
  };
  const editNote = async () => {
    const a = await ask({ title: `Note on ${a1(ar, ac)}`, input: { value: cell?.n ?? '', label: 'Note', placeholder: 'Leave empty to remove it' }, buttons: [{ label: 'Cancel', value: '' }, { label: 'Save', value: 'ok', primary: true }] });
    if (a.value === 'ok') commit(setSheet(book, si, setCells(sheet, [{ r: ar, c: ac, cell: { ...cell, n: a.text.trim() || undefined } }])));
  };
  const badName = (n: string) => !/^[A-Za-z_\u00c0-\uffff][\w.\u00c0-\uffff]*$/.test(n) || /^(r|c|true|false)$/i.test(n) || !!parseA1(n) || /^r\d*c\d*$/i.test(n);
  const here = () => { const q = refOf(sheet.name, sel), i = q.lastIndexOf('!') + 1; return q.slice(0, i) + q.slice(i).replace(/\$?([A-Z]+)\$?(\d+)/g, '$$$1$$$2'); };
  const editNames = async () => { const n = await askNames(book.names ?? {}, here(), badName); if (n) commit({ ...book, names: n }); };
  const unrepeat = async () => {
    const q = table(), head = q.r2 > q.r1 && typeof calc.get(si, q.r1, q.c1) === 'string' && Array.from({ length: q.c2 - q.c1 + 1 }, (_, i) => q.c1 + i).some((c) => typeof calc.get(si, q.r1 + 1, c) === 'number' && typeof calc.get(si, q.r1, c) !== 'number');
    const [b, n] = dedupe(book, si, head ? { ...q, r1: q.r1 + 1 } : q, words2);
    commit(b);
    await tell(n ? `${n} repeated ${n === 1 ? 'row' : 'rows'} removed` : 'No repeated rows', `Checked ${rangeText(q)}. Undo brings anything removed back.`);
  };
  const summarise = async () => {
    const q = table(), cs = Array.from({ length: q.c2 - q.c1 + 1 }, (_, i) => q.c1 + i);
    if (q.r2 <= q.r1) return void tell('Nothing to summarise yet', 'Click a cell in a table that has a row of headings, then try again.');
    const a = await askPivot(q, cs.map((c) => words2(q.r1, c)), cs.map((c) => { let n = 0, t = 0; for (let r = q.r1 + 1; r <= q.r2; r++) { const v = calc.get(si, r, c); if (typeof v === 'number' && !isDateFmt(book.styles[sheet.rows[r]?.[c]?.s ?? 0]?.nf)) n++; else if (v != null) t++; } return n > t; }));
    if (!a) return;
    const p = pivot(book, si, q, a.by, a.across, a.of, a.fn, (r, c) => { const v = calc.get(si, r, c); return v instanceof FErr ? null : v; }, words2);
    if (typeof p === 'string') return void tell("Couldn't make the table", p);
    // Keep the look of dates and money, and make the headings bold.
    const nf = (c: number) => book.styles[sheet.rows[q.r1 + 1]?.[c]?.s ?? 0]?.nf, n = Object.keys(p.sheet.rows).length - 1;
    let b: SheetData = { ...book, sheets: [...book.sheets, { ...p.sheet, name: unique('Summary') }] };
    const at = b.sheets.length - 1, row = (r1: number, r2: number, c1: number, c2: number, st: Partial<CellStyle>) => { if (r2 >= r1 && c2 >= c1) b = applyStyle(b, at, { r1, r2, c1, c2 }, st); };
    row(0, 0, 0, p.wide, { b: true }); row(n, n, 0, p.wide, { b: true });
    if (nf(a.by)) row(1, n - 1, 0, 0, { nf: nf(a.by) });
    if (a.across != null && nf(a.across)) row(0, 0, 1, p.wide - 1, { nf: nf(a.across) });
    if (a.fn !== 'COUNT') { const f2 = nf(a.of) ?? (a.fn === 'AVERAGE' ? '#,##0.00' : undefined); if (f2) row(1, n, 1, p.wide, { nf: f2 }); }
    commit(b, at); setAnchor({ r: 0, c: 0 }); setHead({ r: 0, c: 0 });
  };
  const setHidden = (axis: 'r' | 'c', hide: boolean) => {
    const k = axis === 'r' ? 'rowH' : 'colW', m = { ...sheet[k] }, a = axis === 'r' ? sel.r1 : sel.c1, z = Math.min(axis === 'r' ? sel.r2 : sel.c2, a + 5000);
    // With one line selected, "show" means everything that is hidden.
    if (hide) for (let i = a; i <= z; i++) m[i] = 0; else for (const i in m) if (m[i] === 0 && (a === z || (+i >= a && +i <= z))) delete m[i];
    put({ [k]: m });
  };
  const decimals = (d: 1 | -1) => commit(applyStyle(book, si, sel, (s) => {
    const nf = s.nf && s.nf !== 'General' ? s.nf : '0';
    if (isDateFmt(nf) || nf === '@') return s;
    return { ...s, nf: nf.split(';').map((p) => p.replace(/([#0?][#0?,]*)(?:\.([0#?]+))?(?=[^"]*(?:"[^"]*"[^"]*)*$)/, (_m, w: string, f = '') => { const n = Math.max(0, Math.min(12, f.length + d)); return w + (n ? '.' + '0'.repeat(n) : ''); })).join(';') };
  }));
  const customFormat = async () => { const a = await ask({ title: 'Number format', body: 'Use 0 and # for digits, and d, m, y, h and s for dates and times. For example: #,##0.0 "kg" or dddd d mmmm.', input: { value: style.nf ?? '', label: 'Format code' }, buttons: [{ label: 'Cancel', value: '' }, { label: 'Use', value: 'ok', primary: true }] }); if (a.value === 'ok') look({ nf: a.text.trim() || undefined }); };

  /* ---- find and replace ---- */
  const search = (re: RegExp | null, from: SheetData = book) => {
    const list: Pos[] = [], s = from.sheets[si], cc = from === book ? calc : new Calc(from), gone = filteredOut(from, cc, si);
    if (re) for (const r of Object.keys(s.rows).map(Number).sort((x, y) => x - y)) if (!gone.has(r) && s.rowH[r] !== 0) for (const c of Object.keys(s.rows[r]).map(Number).sort((x, y) => x - y)) { const x = s.rows[r][c]; re.lastIndex = 0; if (re.test(shown(from, cc, si, r, c)) || (x.f != null && ((re.lastIndex = 0), re.test('=' + x.f)))) list.push({ r, c }); }
    return list;
  };
  const visit = (list: Pos[], at: number, re: RegExp | null) => { setFound({ list, at, re }); const p = list[at]; if (p) { setAnchor(p); setHead(p); reveal(p); } };
  const swap = (all: boolean, by: string) => {
    if (!found.re) return;
    let b = book;
    const list: { r: number; c: number; cell: Cell | undefined }[] = [];
    let locked = 0;
    for (const p of all ? search(found.re) : [found.list[found.at]].filter(Boolean)) {
      const x = sheet.rows[p.r]?.[p.c];
      if (!x) continue;
      found.re.lastIndex = 0;
      const was = editText(x, book.styles[x.s ?? 0]), now = was.replace(found.re, () => by);
      if (now === was) { locked++; continue; } // only the displayed result matches
      const m = makeCell(now, x, b.styles);
      if (m.nf && m.cell) { let i; [b, i] = styleIndex(b, { ...b.styles[m.cell.s ?? 0], nf: m.nf }); m.cell.s = i; }
      list.push({ ...p, cell: m.cell });
    }
    if (list.length) { b = setSheet(b, si, setCells(b.sheets[si], list)); commit(b); }
    const next = search(found.re, b);
    if (all) { setFound({ list: next, at: next.length ? 0 : -1, re: found.re }); void tell(`${list.length} ${list.length === 1 ? 'cell' : 'cells'} changed`, locked ? `${locked} more ${locked === 1 ? 'shows' : 'show'} this text as the result of a formula or format, so nothing was changed there.` : undefined); }
    else { const p = found.list[found.at]; let i = next.findIndex((q) => q.r > p.r || (q.r === p.r && q.c > p.c)); if (i < 0) i = next.length ? 0 : -1; visit(next, i, found.re); }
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
  const jump = (t: string) => {
    // A name goes to its cells, or is given to the selected ones.
    const n = t.trim(), known = Object.entries(book.names ?? {}).find(([k]) => k.toLowerCase() === n.toLowerCase());
    if (known) { const f = findRef(known[1], book, si); if (!f) return; if (f.si !== si) setSi(f.si); setExtra((e) => ({ r: Math.max(e.r, f.rect.r2 + 50), c: Math.max(e.c, f.rect.c2 + 10) })); setAnchor({ r: f.rect.r1, c: f.rect.c1 }); setHead({ r: f.rect.r2, c: f.rect.c2 }); return void requestAnimationFrame(() => grid.current?.focus({ preventScroll: true })); }
    if (n && !badName(n)) { commit({ ...book, names: { ...book.names, [n]: here() } }); return void grid.current?.focus({ preventScroll: true }); }
    const q = parseRange(t.trim().toUpperCase()); if (q && q.r2 < MAXR && q.c2 < MAXC) { setExtra((e) => ({ r: Math.max(e.r, q.r2 + 50), c: Math.max(e.c, q.c2 + 10) })); setAnchor({ r: q.r1, c: q.c1 }); setHead({ r: q.r2, c: q.c2 }); requestAnimationFrame(() => { const g = grid.current!; if (q.r1 < rows && q.c1 < cols) reveal({ r: q.r1, c: q.c1 }); else { g.scrollTop = Math.max(0, (q.r1 - 3) * DEF_H); g.scrollLeft = Math.max(0, (q.c1 - 2) * DEF_W); } g.focus({ preventScroll: true }); }); } };
  // What sits in the frozen part doesn't move, so things drawn over it shift with the view.
  const dx = (c: number) => (c < fc ? view.x : 0), dy = (r: number) => (r < fr ? view.y : 0);
  const covered = (r: number, c: number) => (r >= fr && fr > 0 && Y[Math.min(r + 1, rows)] - view.y <= Y[fr]) || (c >= fc && fc > 0 && X[Math.min(c + 1, cols)] - view.x <= X[fc]);
  const fl = sheet.filter, noteAt = tip ?? (cell?.n && !edit ? { r: ar, c: ac } : null), limit = !edit && validAt(sheet, ar, ac);
  /** One part of the sheet: cells, selection and filter buttons. */
  const pane = (a: number, b: number, c: number, d: number) => (
    <>
      <Cells book={book} si={si} calc={calc} rules={rules} X={X} Y={Y} r0={a} r1={b} c0={c} c1={d} />
      <div className="sel" style={box(sel)} />
      <div className="cur" style={box(active ?? { r1: ar, c1: ac, r2: ar, c2: ac })} />
      {fillTo && <div className="fillbox" style={box(fillTo)} />}
      {fl && fl.r1 >= a && fl.r1 <= b && Array.from({ length: Math.max(0, Math.min(fl.c2, d) - Math.max(fl.c1, c) + 1) }, (_, i) => Math.max(fl.c1, c) + i).map((k) => X[k + 1] > X[k] && (
        <div key={k} className={`fbtn ${fl.cols[k] ? 'on' : ''}`} style={{ left: X[k + 1] - 21, top: Y[fl.r1 + 1] - 20 }}>
          <Pop out icon={fl.cols[k] ? ListFilter : ChevronDown} label={`Filter ${words2(fl.r1, k) || colName(k)}`}>{(close) => <FilterPanel book={book} si={si} calc={calc} c={k} close={close} sort={(dir) => sort2(dir, k)} apply={(v) => put({ filter: filterFor(fl, k, v) })} />}</Pop>
        </div>
      ))}
    </>
  );
  const sort2 = (dir: 1 | -1, k: number) => {
    const a = { r1: fl!.r1 + 1, r2: fl!.r2 }, val = (r: number) => { const v = calc.get(si, r, k); return v instanceof FErr ? null : v; };
    commit(sortRows(book, si, { ...fl!, ...a }, val, dir));
  };
  const heads = (axis: 'r' | 'c', a: number, b: number) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i).map((i) => (axis === 'c' ? X[i + 1] > X[i] && (
    <div key={i} className={i >= sel.c1 && i <= sel.c2 ? 'on' : ''} style={{ left: X[i], width: X[i + 1] - X[i] }}>{colName(i)}<i onPointerDown={(e) => resize('c', i, e)} onDoubleClick={() => autoFit(i)} /></div>
  ) : Y[i + 1] > Y[i] && (
    <div key={i} className={i >= sel.r1 && i <= sel.r2 ? 'on' : ''} style={{ top: Y[i], height: Y[i + 1] - Y[i] }}>{i + 1}<i onPointerDown={(e) => resize('r', i, e)} /></div>
  )));

  return (
    <>
      <nav className="tools" aria-label="Formatting">
        <FontPop value={style.font ?? 'Calibri'} onPick={(x) => look({ font: x })} />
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
        <Pop icon={Hash} label="Number format">{(close) => FORMATS.map(([n, nf]) => <Item key={n} on={style.nf === nf} onClick={() => { look({ nf }); close(); }}>{n} <small>{nf && nf !== '@' ? format(n === 'Percent' ? 0.1234 : isDateFmt(nf) ? 46000.5 : 1234.5, nf).text : ''}</small></Item>).concat(<Item key="own" onClick={() => { close(); customFormat(); }}>Custom…</Item>)}</Pop>
        <Btn icon={DecimalsArrowLeft} label="Fewer decimals" onClick={() => decimals(-1)} />
        <Btn icon={DecimalsArrowRight} label="More decimals" onClick={() => decimals(1)} />
        <Pop icon={Sigma} label="Functions">{(close) => ([['SUM', 'Sum'], ['AVERAGE', 'Average'], ['COUNT', 'Count'], ['MIN', 'Smallest'], ['MAX', 'Largest']] as const).map(([k, n]) => <Item key={k} onClick={() => { close(); total(k); }}>{n}</Item>)}</Pop>
        <Btn icon={ArrowDownAZ} label="Sort A to Z" onClick={() => sort(1)} />
        <Btn icon={ArrowUpAZ} label="Sort Z to A" onClick={() => sort(-1)} />
        <Pop icon={ListFilter} label="Data tools" text="Data">
          {(close) => { const go2 = (x: () => void) => () => { close(); finish(); x(); }; return (
            <>
              <Item icon={ListFilter} on={!!sheet.filter} onClick={go2(toggleFilter)}>{sheet.filter ? 'Remove filter' : 'Filter'}</Item>
              <Item icon={Highlighter} onClick={go2(editRules)}>Colour rules…</Item>
              <Item icon={ListChecks} onClick={go2(editLimit)}>Dropdowns and limits…</Item>
              <Item icon={TableProperties} onClick={go2(summarise)}>Summary table…</Item>
              <Item icon={CopyMinus} onClick={go2(unrepeat)}>Remove repeated rows</Item>
              <Item icon={Tag} onClick={go2(editNames)}>Name cells…</Item>
              <Item icon={MessageSquare} onClick={go2(editNote)}>{cell?.n ? 'Edit note…' : 'Add note…'}</Item>
            </>
          ); }}
        </Pop>
        <ChartPop onPick={addChart} />
        {picked && <>{picked.chart && <EditChartBtn onClick={() => changeChart(picked)} />}<Btn icon={Trash2} label="Delete chart" onClick={dropChart} /></>}
        <Pop icon={Rows3} label="Rows and columns">
          {(close) => { const go2 = (x: () => void) => () => { x(); close(); }; return (
            <>
              <Item icon={Plus} onClick={go2(() => shift('r', sel.r1, nRows))}>Row above</Item><Item icon={Plus} onClick={go2(() => shift('r', sel.r1 + nRows, nRows))}>Row below</Item>
              <Item icon={Plus} onClick={go2(() => shift('c', sel.c1, nCols))}>Column left</Item><Item icon={Plus} onClick={go2(() => shift('c', sel.c1 + nCols, nCols))}>Column right</Item>
              <Item icon={Trash2} danger onClick={go2(() => shift('r', sel.r1, -nRows))}>Delete {nRows > 1 ? `${nRows} rows` : 'row'}</Item>
              <Item icon={Trash2} danger onClick={go2(() => shift('c', sel.c1, -nCols))}>Delete {nCols > 1 ? `${nCols} columns` : 'column'}</Item>
              <h3>Keep in view</h3>
              {fz ? <Item icon={Snowflake} on onClick={go2(() => put({ freeze: undefined }))}>Unfreeze</Item> : <>
                <Item icon={Snowflake} onClick={go2(() => put({ freeze: { r: 1, c: 0 } }))}>Freeze first row</Item>
                <Item icon={Snowflake} onClick={go2(() => put({ freeze: { r: 0, c: 1 } }))}>Freeze first column</Item>
                {(ar > 0 || ac > 0) && <Item icon={Snowflake} onClick={go2(() => { put({ freeze: { r: Math.min(ar, 500), c: Math.min(ac, 100) } }); grid.current!.scrollTo(0, 0); })}>Freeze above and left of {a1(ar, ac)}</Item>}
              </>}
              <h3>Size</h3>
              <Item icon={EyeOff} onClick={go2(() => setHidden('r', true))}>Hide {nRows > 1 ? 'rows' : 'row'}</Item><Item icon={EyeOff} onClick={go2(() => setHidden('c', true))}>Hide {nCols > 1 ? 'columns' : 'column'}</Item>
              {Object.values(sheet.rowH).includes(0) && <Item icon={Eye} onClick={go2(() => setHidden('r', false))}>Show hidden rows</Item>}{Object.values(sheet.colW).includes(0) && <Item icon={Eye} onClick={go2(() => setHidden('c', false))}>Show hidden columns</Item>}
              <Item icon={MoveHorizontal} onClick={go2(() => autoFit(sel.c1, Math.min(sel.c2, Math.max(u.c, sel.c1))))}>Fit column to text</Item>
            </>
          ); }}
        </Pop>
        <Pop icon={Ellipsis} label="More tools">
          {(close) => { const k = clip.current, go2 = (x: () => void) => () => { close(); x(); }; return (
            <>
              <Item icon={Paintbrush} on={brush != null} onClick={go2(() => setBrush(brush == null ? cell?.s ?? 0 : null))}>Copy look to other cells</Item>
              <Item icon={Strikethrough} on={style.s} onClick={go2(() => look({ s: !style.s }))}>Strikethrough</Item>
              <Item icon={ArrowUpToLine} on={style.valign === 'top'} onClick={go2(() => look({ valign: 'top' }))}>Align top</Item><Item icon={FoldVertical} on={style.valign === 'middle'} onClick={go2(() => look({ valign: 'middle' }))}>Align middle</Item><Item icon={ArrowDownToLine} on={!style.valign || style.valign === 'bottom'} onClick={go2(() => look({ valign: undefined }))}>Align bottom</Item>
              <Item icon={Eraser} onClick={go2(() => commit(applyStyle(book, si, sel, () => ({}))))}>Clear look</Item>
              <h3>Paste only</h3>
              <Item icon={ClipboardPaste} disabled={!k} onClick={go2(() => place(k!, 'values'))}>Values <small>Ctrl+Shift+V</small></Item><Item icon={ClipboardPaste} disabled={!k} onClick={go2(() => place(k!, 'look'))}>Look</Item><Item icon={ClipboardPaste} disabled={!k} onClick={go2(() => place(k!, 'turn'))}>Rows as columns</Item>
            </>
          ); }}
        </Pop>
        <Btn icon={Search} label="Find and replace" on={finding} onClick={() => setFinding(!finding)} />
      </nav>
      {finding && <FindBar onClose={() => { setFinding(false); grid.current?.focus({ preventScroll: true }); }} f={{ count: found.list.length, at: found.at, find: (t, exact) => { const re = t ? matcher(t, exact) : null, l = search(re); let i = l.findIndex((p) => p.r > ar || (p.r === ar && p.c >= ac)); if (i < 0) i = l.length ? 0 : -1; visit(l, i, re); }, step: (d) => { const l = search(found.re); if (l.length) visit(l, (found.at + d + l.length) % l.length, found.re); }, replace: (by) => swap(false, by), replaceAll: (by) => swap(true, by) }} />}
      <div className="fbar">
        <input className="ref" aria-label="Cell address" key={a1(ar, ac)} defaultValue={a1(ar, ac)} onFocus={(e) => e.target.select()} onKeyDown={(e) => { if (e.key === 'Enter') jump(e.currentTarget.value); }} />
        <input ref={bar} className="formula" aria-label="Cell contents" value={edit ? edit.text : editText(cell, style)} placeholder="Type a value or =formula" enterKeyHint="done" autoCapitalize="off" autoCorrect="off" spellCheck={false}
          onFocus={() => !edit && setEdit({ text: editText(cell, style), at: 'bar' })} onChange={(e) => setEdit({ text: e.target.value, at: 'bar' })} onKeyDown={editKey} />
        {edit && <><Btn icon={Close} label="Cancel" onClick={() => setEdit(null)} /><Btn icon={Check} label="Enter" onClick={() => finish()} /></>}
        {hints.length > 0 && <div className="hints">{hints.map((h) => <button key={h} type="button" onPointerDown={(e) => { e.preventDefault(); complete(h); }}>{h}</button>)}</div>}
      </div>
      <div ref={grid} className="grid-box" tabIndex={0} role="grid" aria-label={`${sheet.name}, cell ${a1(ar, ac)}`} aria-rowcount={rows} aria-colcount={cols} onKeyDown={key} onPointerDown={down} onPointerMove={hover} onPointerLeave={() => setTip(null)} onClick={tap} onDoubleClick={(e) => { if (!(e.target as HTMLElement).closest('.colh, .rowh, ' + OWN) && !edit) begin(); }} style={brush != null ? { cursor: 'copy' } : undefined}>
        <div className="canvas" style={{ width: X[cols] + HEAD_W, height: Y[rows] + HEAD_H }}>
          <button type="button" className="corner" style={{ width: HEAD_W, height: HEAD_H, marginBottom: -HEAD_H }} aria-label="Select all" onPointerDown={(e) => { e.preventDefault(); e.stopPropagation(); finish(); setAnchor({ r: 0, c: 0 }); setHead({ r: MAXR - 1, c: MAXC - 1 }); }} />
          <div className="colh" style={{ height: HEAD_H, width: X[cols] + HEAD_W }} onPointerDown={(e) => { e.stopPropagation(); pickHead('c', e); }} onClick={(e) => e.stopPropagation()}>
            <section style={{ left: HEAD_W, width: X[cols] }}>{heads('c', Math.max(fc, c0), c1)}</section>
            {fc > 0 && <aside className="edge-c" style={{ left: HEAD_W, width: X[fc] }}>{heads('c', 0, fc - 1)}</aside>}
          </div>
          {fr > 0 && (
            <div className="frozen" style={{ top: HEAD_H, width: X[cols] + HEAD_W, height: Y[fr], marginBottom: -Y[fr], zIndex: 4 }}>
              <div className="cells edge-r" style={{ left: HEAD_W, width: X[cols], height: Y[fr] }}>{pane(0, fr - 1, Math.max(fc, c0), c1)}</div>
              <div className="rowh" style={{ width: HEAD_W, height: Y[fr] }} onPointerDown={(e) => { e.stopPropagation(); pickHead('r', e); }} onClick={(e) => e.stopPropagation()}>{heads('r', 0, fr - 1)}</div>
              {fc > 0 && <div className="frozen edge-r edge-c" style={{ left: HEAD_W, width: X[fc], height: Y[fr], marginTop: -Y[fr] }}>{pane(0, fr - 1, 0, fc - 1)}</div>}
            </div>
          )}
          {fc > 0 && <div className="frozen edge-c" style={{ left: HEAD_W, width: X[fc], height: Y[rows], marginBottom: -Y[rows], zIndex: 2 }}>{pane(Math.max(fr, r0), r1, 0, fc - 1)}</div>}
          <div className="rowh" style={{ width: HEAD_W, height: Y[rows] }} onPointerDown={(e) => { e.stopPropagation(); pickHead('r', e); }} onClick={(e) => e.stopPropagation()}>
            {heads('r', Math.max(fr, r0), r1)}
          </div>
          <div className="cells" style={{ left: HEAD_W, top: HEAD_H, width: X[cols], height: Y[rows] }}>
            {pane(r0, r1, c0, c1)}
            {sheet.charts?.map((o) => { const c = ghost?.id === o.id ? ghost : o; return <ChartBox key={c.id} c={c} book={book} calc={calc} on={c.id === chartId} onDown={dragChart} />; })}
            {limit && limit.kind === 'list' && !covered(ar, ac) && <div className="fbtn pick" style={{ left: X[Math.min((active?.c2 ?? ac) + 1, cols)] + dx(ac) + 1, top: Y[ar] + dy(ar) }}><Pop out icon={ChevronDown} label="Choose from the list">{(close) => choices(book, calc, si, limit).map((x) => <Item key={x} on={words2(ar, ac) === x} onClick={() => { close(); const m = makeCell(x, cell, book.styles); commit(setSheet(book, si, setCells(sheet, [{ r: ar, c: ac, cell: m.cell }]))); }}>{x}</Item>)}</Pop></div>}
            {noteAt && !covered(noteAt.r, noteAt.c) && <div className="note" style={{ left: X[noteAt.c + 1] + dx(noteAt.c) + (limit && !tip ? 32 : 8), top: Y[noteAt.r] + dy(noteAt.r) }}>{sheet.rows[noteAt.r]?.[noteAt.c]?.n}</div>}
            {!edit && !picked && !covered(sel.r2, sel.c2) && <div className="handle" style={{ left: Math.min(X[Math.min(sel.c2 + 1, cols)], X[cols]) + dx(sel.c2), top: Math.min(Y[Math.min(sel.r2 + 1, rows)], Y[rows]) + dy(sel.r2) }} onPointerDown={handle} />}
            {edit?.at === 'cell' && caret && (
              <textarea ref={cellInput} className="ce" aria-label={`Editing ${a1(ar, ac)}`} value={edit.text} rows={1} autoCapitalize="off" spellCheck={false}
                style={{ left: caret.left + dx(ac), top: caret.top + dy(ar), minWidth: caret.width + 1, minHeight: caret.height + 1, width: Math.min(480, Math.max(caret.width + 1, edit.text.split('\n').reduce((n, l) => Math.max(n, l.length), 0) * 8.2 + 16)), height: Math.max(caret.height + 1, edit.text.split('\n').length * 20 + 2) }}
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
/** Tick the values to keep. */
function FilterPanel({ book, si, calc, c, close, sort, apply }: { book: SheetData; si: number; calc: Calc; c: number; close: () => void; sort: (d: 1 | -1) => void; apply: (v: string[] | null) => void }) {
  const f = book.sheets[si].filter!;
  const all = useMemo(() => {
    // Only offer values that the other columns' filters let through.
    const out = filteredOut(setSheet(book, si, { ...book.sheets[si], filter: filterFor(f, c, null) }), calc, si), m = new Map<string, string>();
    for (let r = f.r1 + 1; r <= f.r2; r++) if (!out.has(r)) { const t = shown(book, calc, si, r, c); if (!m.has(t.toLowerCase())) m.set(t.toLowerCase(), t); }
    return [...m.values()].sort((a, b) => (a === '' ? 1 : b === '' ? -1 : a.localeCompare(b, undefined, { numeric: true })));
  }, [book, c]);
  const [on, setOn] = useState(() => new Set(f.cols[c]?.map((x) => x.toLowerCase()) ?? all.map((x) => x.toLowerCase()))), [q, setQ] = useState('');
  const list = all.filter((x) => x.toLowerCase().includes(q.trim().toLowerCase())), keys = list.map((x) => x.toLowerCase()), every = keys.every((k) => on.has(k));
  const save = () => { const v = all.filter((x) => on.has(x.toLowerCase()) && (!q.trim() || keys.includes(x.toLowerCase()))); apply(v.length === all.length ? null : v); close(); };
  return (
    <div className="filter-panel">
      <Item icon={ArrowDownAZ} onClick={() => { sort(1); close(); }}>Sort A to Z</Item><Item icon={ArrowUpAZ} onClick={() => { sort(-1); close(); }}>Sort Z to A</Item>
      <input aria-label="Search values" placeholder="Search" value={q} onChange={(e) => setQ(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter' && list.length) save(); }} />
      <label className="tick"><input type="checkbox" checked={every} onChange={() => { const n = new Set(on); for (const k of keys) if (every) n.delete(k); else n.add(k); setOn(n); }} /><b>All</b></label>
      <div className="ticks">{list.slice(0, 1000).map((x) => <label key={x} className="tick"><input type="checkbox" checked={on.has(x.toLowerCase())} onChange={() => { const n = new Set(on), k = x.toLowerCase(); if (!n.delete(k)) n.add(k); setOn(n); }} />{x || <i>Empty</i>}</label>)}</div>
      <div className="dialog-buttons"><button type="button" className="big" onClick={() => { apply(null); close(); }}>Clear</button><button type="button" className="big primary" disabled={!keys.some((k) => on.has(k))} onClick={save}>Show</button></div>
    </div>
  );
}
const Cells = memo(function Cells({ book, si, calc, rules, X, Y, r0, r1, c0, c1 }: { book: SheetData; si: number; calc: Calc; rules: Rules; X: Float64Array; Y: Float64Array; r0: number; r1: number; c0: number; c1: number }) {
  const s = book.sheets[si], out: React.ReactNode[] = [], hidden = new Set<string>();
  const paint = (r: number, c: number, r2: number, c2: number, m: boolean) => {
    const x = s.rows[r]?.[c], rule = s.conds && rules.look(r, c);
    if (!x && !m && !rule) return;
    const v = x ? (x.f != null ? calc.get(si, r, c) : x.v) : null, st = rule?.style ? { ...book.styles[x?.s ?? 0], ...rule.style } : book.styles[x?.s ?? 0], t = format(v, st?.nf);
    const w = X[Math.min(c2 + 1, X.length - 1)] - X[c], h = Y[Math.min(r2 + 1, Y.length - 1)] - Y[r];
    if (w <= 0 || h <= 0) return;
    let width = w, text = t.text;
    // Long text runs over empty neighbours; numbers that don't fit show ###.
    if (typeof v === 'string' && !st?.wrap && !m && (st?.align ?? 'left') === 'left' && text.length * 5 > w) for (let k = c + 1; k < X.length - 1 && k < c + 40 && !s.rows[r]?.[k]?.f && s.rows[r]?.[k]?.v == null && !hidden.has(`${r},${k}`); k++) width = X[k + 1] - X[c];
    else if (typeof v === 'number' && text.length * (st?.size ?? 11) * 0.62 > w + 6) text = '#'.repeat(Math.max(1, Math.floor(w / 9)));
    out.push(<div key={`${r},${c}`} className={`cell${m ? ' merged' : ''}${v instanceof FErr ? ' err' : ''}`} style={{ left: X[c], top: Y[r], width: w, height: h, ...cellCss(st, v, t.color), ...(rule?.bar ? barCss(rule.bar) : {}) }}>{width > w ? <span style={{ width: width - 6 }}>{text}</span> : <span>{text}</span>}{x?.n && <b className="noted" />}</div>);
  };
  for (const m of s.merges) if (m.r1 <= r1 && m.r2 >= r0 && m.c1 <= c1 && m.c2 >= c0) for (let r = Math.max(m.r1, r0); r <= Math.min(m.r2, r1); r++) for (let c = Math.max(m.c1, c0 - 40); c <= Math.min(m.c2, c1); c++) hidden.add(`${r},${c}`);
  // Start a little to the left so overflowing text from just off-screen still shows.
  for (let r = r0; r <= r1; r++) if (s.rows[r] || s.conds) for (let c = Math.max(0, c0 - 12); c <= c1; c++) if (!hidden.has(`${r},${c}`)) paint(r, c, r, c, false);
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
export const barCss = (b: { color: string; part: number }): React.CSSProperties => ({ backgroundImage: `linear-gradient(to right, ${b.color}aa ${Math.round(b.part * 100)}%, transparent ${Math.round(b.part * 100)}%)` });
/** A cell without its contents keeps its look and its note. */
const emptied = (x: Cell): Cell | undefined => (x.s || x.n ? { ...(x.s ? { s: x.s } : {}), ...(x.n ? { n: x.n } : {}) } : undefined);
function closeParens(f: string): string {
  const t = f.replace(/"[^"]*"/g, ''), n = (t.match(/\(/g)?.length ?? 0) - (t.match(/\)/g)?.length ?? 0);
  return n > 0 ? f + ')'.repeat(n) : f;
}
