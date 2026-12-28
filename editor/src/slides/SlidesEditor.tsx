import { EditorContent, useEditor } from '@tiptap/react';
import type { Editor } from '@tiptap/react';
import { AlignCenterHorizontal, AlignCenterVertical, AlignEndHorizontal, AlignEndVertical, AlignStartHorizontal, AlignStartVertical, AlignVerticalJustifyCenter, ArrowDown, ArrowDownToLine, ArrowUp, ArrowUpToLine, ChevronDown, ChevronUp, Circle, Copy, Diamond, Hash, Image as ImageIcon, Layers, LayoutTemplate, MoveRight, NotebookPen, PaintBucket, Play, Plus, Presentation, Search, Shapes, Slash, Square, SquareDashed, Table2, Trash2, Triangle, Type } from 'lucide-react';
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import type { EditorProps } from '../app/App';
import { FindBar, matcher } from '../app/FindBar';
import { Btn, Colors, Item, Pop, Sep, tell } from '../app/ui';
import { ChartPop, EditChartBtn, editChart } from '../chart/ChartDialog';
import { chartLabel, sampleChart } from '../chart/model';
import { linkClick } from '../doc/DocEditor';
import { extensions } from '../doc/extensions';
import TextTools, { pickImage, readImage, TablePick } from '../doc/TextTools';
import { plainText } from '../formats/rich';
import { newSlide, SLIDE_DEFAULTS, textEl, uid, type Node, type ChartType, type ShapeKind, type Slide, type SlideEl, type SlidesData, type Transition } from '../types';
import { findSlides, replaceSlides } from './find';
import { openAudience, Present, Presenter } from './Present';
import { Body, place, SlideView, textCss } from './SlideView';

const SHAPES: [ShapeKind, string, typeof Square][] = [['rect', 'Rectangle', Square], ['roundRect', 'Rounded', SquareDashed], ['ellipse', 'Circle', Circle], ['triangle', 'Triangle', Triangle], ['diamond', 'Diamond', Diamond], ['rightArrow', 'Arrow', MoveRight], ['line', 'Line', Slash]];
const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;
const canText = (e: SlideEl | undefined) => !!e && (e.type === 'table' || (e.type === 'shape' && e.shape !== 'line'));
const words = (e: SlideEl) => (e.chart ? chartLabel(e.chart) : plainText(e.doc)) || ' ';
const TRANSITIONS: [Transition | undefined, string][] = [[undefined, 'None'], ['fade', 'Fade'], ['push', 'Push'], ['wipe', 'Wipe'], ['cover', 'Slide over']];
const isNumber = (e: SlideEl) => plainText(e.doc).trim() === '#' && JSON.stringify(e.doc).includes('"slideNum"');
let copied: { els: SlideEl[]; from: string } | null = null;

export default function SlidesEditor({ data, onChange, onApi }: EditorProps<SlidesData>) {
  const [d, setD] = useState(data);
  const [at, setAt] = useState(0);
  const [selId, setSel] = useState<string | null>(null);
  const [editing, setEditing] = useState(false);
  const [ed, setEd] = useState<Editor | null>(null);
  const [scale, setScale] = useState(0.5);
  const [ghost, setGhost] = useState<SlideEl | null>(null);
  const [guides, setGuides] = useState<{ x?: number; y?: number }>({});
  const [present, setPresent] = useState(false), [presenter, setPresenter] = useState<{ win: Window | null } | null>(null);
  // Other boxes picked with Shift, besides the main one.
  const [extra, setExtra] = useState<string[]>([]);
  const [noting, setNoting] = useState(() => innerWidth > 640 && data.slides.some((s) => s.notes));
  const [finding, setFinding] = useState(false), [query, setQuery] = useState<RegExp | null>(null), [hitAt, setHitAt] = useState(0);
  const stage = useRef<HTMLDivElement>(null), surface = useRef<HTMLDivElement>(null);
  const undo = useRef<{ d: SlidesData; at: number }[]>([]), redo = useRef<{ d: SlidesData; at: number }[]>([]), lastTag = useRef('');
  const i = Math.min(at, d.slides.length - 1), slide = d.slides[i], sel = slide.els.find((e) => e.id === selId), group = sel ? slide.els.filter((e) => e === sel || extra.includes(e.id)) : [];
  const now = useRef(d); now.current = d;

  /** `tag` groups a run of edits (typing, dragging a colour) into one undo step. */
  const commit = useCallback((n: SlidesData, tag = '', to = i) => {
    if (!tag || tag !== lastTag.current) { undo.current.push({ d: now.current, at: i }); if (undo.current.length > 200) undo.current.shift(); }
    lastTag.current = tag; redo.current = []; now.current = n;
    setD(n); setAt(to); onChange(n);
  }, [i, onChange]);
  const travel = useCallback((from: typeof undo, to: typeof undo) => {
    const s = from.current.pop();
    if (!s) return;
    to.current.push({ d: now.current, at: i }); lastTag.current = ''; now.current = s.d;
    setEditing(false); setD(s.d); setAt(s.at); onChange(s.d);
  }, [i, onChange]);
  useEffect(() => { onApi({ undo: () => travel(undo, redo), redo: () => travel(redo, undo), canUndo: undo.current.length > 0, canRedo: redo.current.length > 0 }); }, [d, travel, onApi]);
  const setSlide = (s: Slide, tag = '') => commit({ ...now.current, slides: now.current.slides.map((x, k) => (k === i ? s : x)) }, tag);
  const patch = (id: string, p: Partial<SlideEl>, tag = '') => { const s = now.current.slides[i]; setSlide({ ...s, els: s.els.map((e) => (e.id === id ? { ...e, ...p } : e)) }, tag); };
  const add = (e: SlideEl, edit = false) => { setSlide({ ...slide, els: [...slide.els, e] }); setSel(e.id); setEditing(edit); };
  const remove = () => { if (!sel) return; setSlide({ ...slide, els: slide.els.filter((e) => !group.includes(e)) }); setSel(null); setExtra([]); setEditing(false); };
  const dup = (e: SlideEl, from = slide.id): SlideEl | null => {
    // XML from another slide points at that slide's pictures, so only keep it within the same one.
    if (from !== slide.id) { if (e.type === 'raw') return null; const { raw: _r, part: _p, ...rest } = e; e = rest; }
    return { ...e, id: uid(), x: e.x + 20, y: e.y + 20 };
  };
  const addAll = (els: (SlideEl | null)[]) => { const n = els.filter((e) => !!e); if (!n.length) return; setSlide({ ...slide, els: [...slide.els, ...n] }); setSel(n[0].id); setExtra(n.slice(1).map((e) => e.id)); setEditing(false); };
  const patchAll = (f: (e: SlideEl) => Partial<SlideEl>, tag = '') => { const s = now.current.slides[i], ids = group.map((e) => e.id); setSlide({ ...s, els: s.els.map((e) => (ids.includes(e.id) ? { ...e, ...f(e) } : e)) }, tag); };
  const order = (to: 'front' | 'back' | 1 | -1) => {
    const rest = slide.els.filter((e) => !group.includes(e));
    if (!group.length) return;
    // One step up or down passes one neighbour.
    const below = rest.filter((e) => slide.els.indexOf(e) < slide.els.indexOf(group[0])).length, k = to === 'front' ? rest.length : to === 'back' ? 0 : Math.max(0, Math.min(rest.length, below + to));
    setSlide({ ...slide, els: [...rest.slice(0, k), ...group, ...rest.slice(k)] });
  };
  /** Line boxes up with each other, or a single one with the slide. */
  const align = (axis: 'x' | 'y', at: 0 | 0.5 | 1) => {
    const len = axis === 'x' ? 'w' : 'h', one = group.length < 2, a = one ? 0 : Math.min(...group.map((e) => e[axis])), z = one ? d[len] : Math.max(...group.map((e) => e[axis] + e[len]));
    patchAll((e) => ({ [axis]: Math.round(a + (z - a - e[len]) * at) }));
  };
  const spread = (axis: 'x' | 'y') => {
    const len = axis === 'x' ? 'w' : 'h', l = [...group].sort((a, b) => a[axis] + a[len] / 2 - b[axis] - b[len] / 2), a = l[0][axis], z = l[l.length - 1][axis] + l[l.length - 1][len], gap = (z - a - l.reduce((n, e) => n + e[len], 0)) / (l.length - 1), to = new Map<string, number>();
    let p = a;
    for (const e of l) { to.set(e.id, Math.round(p)); p += e[len] + gap; }
    patchAll((e) => ({ [axis]: to.get(e.id)! }));
  };
  const numbered = d.slides.some((s) => s.els.some(isNumber));
  const numbers = () => commit({ ...d, slides: d.slides.map((s) => ({ ...s, els: numbered ? s.els.filter((e) => !isNumber(e)) : [...s.els, textEl(d.w * 0.88, d.h * 0.92, d.w * 0.1, 36, 14, { doc: { type: 'doc', content: [{ type: 'paragraph', attrs: { textAlign: 'right' }, content: [{ type: 'slideNum', marks: [{ type: 'textStyle', attrs: { fontSize: '14pt', ...(dark(s.bg) ? { color: '#ffffff' } : {}) } }] }] }] } })] })) });
  const select = (id: string | null) => { if (id !== selId) { setEditing(false); lastTag.current = ''; } setSel(id); setExtra([]); };
  const goto = (k: number) => { setAt(k); select(null); };
  const hits = findSlides(d, query), hitNow = hits.length ? Math.min(hitAt, hits.length - 1) : -1;
  const showHit = (list: typeof hits, k: number) => { setHitAt(k); const h = list[k]; if (h) { setAt(h.slide); setEditing(false); setExtra([]); setSel(h.el); } };
  const startPresenter = () => setPresenter({ win: openAudience() });

  useLayoutEffect(() => {
    const o = new ResizeObserver(([e]) => { const { width, height } = e.contentRect; setScale(Math.max(0.1, Math.min((width - 24) / d.w, (height - 24) / d.h, 2))); });
    o.observe(stage.current!);
    return () => o.disconnect();
  }, [d.w, d.h]);
  useEffect(() => { document.querySelector('.strip .on')?.scrollIntoView({ block: 'nearest', inline: 'nearest' }); }, [i]);

  const addSlide = (layout: 'title' | 'content' | 'blank') => {
    const s = newSlide(layout), k = d.w / 1280, kh = d.h / 720;
    // Match the deck: same background and artwork as the current slide.
    const n: Slide = { ...s, bg: slide.bg, ...(slide.decor ? { decor: slide.decor } : {}), els: s.els.map((e) => ({ ...e, x: e.x * k, w: e.w * k, y: e.y * kh, h: e.h * kh })) };
    commit({ ...d, slides: [...d.slides.slice(0, i + 1), n, ...d.slides.slice(i + 1)] }, '', i + 1); select(null);
  };
  const dupSlide = () => { commit({ ...d, slides: [...d.slides.slice(0, i + 1), { ...slide, id: uid() }, ...d.slides.slice(i + 1)] }, '', i + 1); select(null); };
  const delSlide = () => { if (d.slides.length < 2) return; commit({ ...d, slides: d.slides.filter((_, k) => k !== i) }, '', Math.max(0, i - (i === d.slides.length - 1 ? 1 : 0))); select(null); };
  const moveSlide = (from: number, to: number) => { if (to < 0 || to >= d.slides.length || from === to) return; const s = [...d.slides]; s.splice(to, 0, ...s.splice(from, 1)); commit({ ...d, slides: s }, '', to); };
  const mid = (w: number, h: number) => ({ x: Math.round((d.w - w) / 2), y: Math.round((d.h - h) / 2), w, h });
  const addImage = (im: { src: string; width: number; height: number } | null) => { if (!im) return; const k = Math.min(1, (d.w * 0.6) / im.width, (d.h * 0.6) / im.height); add({ id: uid(), type: 'image', src: im.src, ...mid(Math.round(im.width * k), Math.round(im.height * k)) }); };
  const addTable = (r: number, c: number) => {
    const w = Math.round(d.w * 0.7), cw = Math.round(w / c);
    add({ id: uid(), type: 'table', ...mid(w, r * 48), doc: { type: 'doc', content: [{ type: 'table', content: Array.from({ length: r }, (_, k) => ({ type: 'tableRow', content: Array.from({ length: c }, () => ({ type: 'tableCell', attrs: { colspan: 1, rowspan: 1, colwidth: [cw], background: k ? null : '#e2e8f0' }, content: [{ type: 'paragraph' }] })) })) }] } });
  };

  const addChart = async (t: ChartType) => { const chart = await editChart(sampleChart(t, 14), 'New chart'); if (chart) add({ id: uid(), type: 'chart', chart, ...mid(Math.round(d.w * 0.6), Math.round(d.h * 0.62)) }); };
  const changeChart = async (e: SlideEl) => { const chart = await editChart(e.chart!); if (chart) patch(e.id, { chart }); };

  /* ---- moving and resizing ---- */
  const drag = (e: React.PointerEvent, el: SlideEl, h: (typeof HANDLES)[number] | 'move' | 'rot') => {
    if (e.button) return;
    e.stopPropagation();
    if (h !== 'move') e.preventDefault();
    if (h === 'move' && e.shiftKey && sel && el.id !== selId) { setEditing(false); return setExtra(extra.includes(el.id) ? extra.filter((x) => x !== el.id) : [...extra, el.id]); }
    const was = selId === el.id && !extra.length, many = h === 'move' && group.length > 1 && group.includes(el);
    if (!many) select(el.id);
    const sx = e.clientX, sy = e.clientY, box = surface.current!.getBoundingClientRect();
    let moved = false, n = el;
    const others = slide.els.filter((x) => x.id !== el.id && !(many && group.includes(x))), vx = [0, d.w / 2, d.w, ...others.flatMap((x) => [x.x, x.x + x.w / 2, x.x + x.w])], vy = [0, d.h / 2, d.h, ...others.flatMap((x) => [x.y, x.y + x.h / 2, x.y + x.h])];
    const move = (m: PointerEvent) => {
      if (m.pointerId !== e.pointerId) return;
      const dx = (m.clientX - sx) / scale, dy = (m.clientY - sy) / scale;
      if (!moved && Math.hypot(m.clientX - sx, m.clientY - sy) < 4) return;
      moved = true;
      if (h === 'rot') {
        const a = (Math.atan2((m.clientY - box.top) / scale - el.y - el.h / 2, (m.clientX - box.left) / scale - el.x - el.w / 2) * 180) / Math.PI + 90, r = Math.round(a / 5) * 5;
        n = { ...el, rot: (((r % 360) + 360) % 360) || undefined };
      } else if (h === 'move') {
        let x = el.x + dx, y = el.y + dy;
        const snap = (v: number, size: number, lines: number[]) => { for (const o of [0, size / 2, size]) for (const l of lines) if (Math.abs(v + o - l) < 6 / scale) return { v: l - o, l }; return { v, l: undefined }; };
        const X = m.altKey ? { v: x, l: undefined } : snap(x, el.w, vx), Y = m.altKey ? { v: y, l: undefined } : snap(y, el.h, vy);
        x = X.v; y = Y.v; setGuides({ x: X.l, y: Y.l });
        n = { ...el, x: Math.round(x), y: Math.round(y) };
      } else {
        // Resize in the element's own axes, keeping the opposite corner still.
        const t = ((el.rot ?? 0) * Math.PI) / 180, lx = dx * Math.cos(t) + dy * Math.sin(t), ly = -dx * Math.sin(t) + dy * Math.cos(t);
        const ex = h.includes('e') ? 1 : h.includes('w') ? -1 : 0, ey = h.includes('s') ? 1 : h.includes('n') ? -1 : 0, min = el.shape === 'line' ? 0 : 12;
        let w = Math.max(min, el.w + lx * ex), hh = Math.max(min, el.h + ly * ey);
        if (ex && ey && (el.type === 'image') !== m.shiftKey && el.h) { const k = Math.max(w / el.w, hh / el.h); w = el.w * k; hh = el.h * k; }
        const cx = ((w - el.w) / 2) * ex, cy = ((hh - el.h) / 2) * ey, mx = el.x + el.w / 2 + cx * Math.cos(t) - cy * Math.sin(t), my = el.y + el.h / 2 + cx * Math.sin(t) + cy * Math.cos(t);
        n = { ...el, x: Math.round(mx - w / 2), y: Math.round(my - hh / 2), w: Math.round(w), h: Math.round(hh) };
      }
      setGhost(n);
    };
    const up = (m: PointerEvent) => {
      if (m.pointerId !== e.pointerId) return;
      removeEventListener('pointermove', move); removeEventListener('pointerup', up); removeEventListener('pointercancel', up);
      setGhost(null); setGuides({});
      if (many && moved && m.type === 'pointerup') patchAll((q) => ({ x: q.x + n.x - el.x, y: q.y + n.y - el.y }));
      else if (many && !moved) select(el.id);
      else if (moved && m.type === 'pointerup') patch(el.id, { x: n.x, y: n.y, w: n.w, h: n.h, rot: n.rot });
      else if (!moved && h !== 'rot' && was && canText(el)) setEditing(true); // second click edits text
    };
    addEventListener('pointermove', move); addEventListener('pointerup', up); addEventListener('pointercancel', up);
  };

  useEffect(() => {
    if (present || presenter) return;
    const typing = () => { const a = document.activeElement as HTMLElement | null; return !!a && (a.isContentEditable || /INPUT|TEXTAREA/.test(a.tagName)); };
    const key = (e: KeyboardEvent) => {
      const ctrl = e.ctrlKey || e.metaKey;
      if (e.key === 'F5') { e.preventDefault(); return e.shiftKey ? setPresent(true) : e.altKey ? startPresenter() : (goto(0), setPresent(true)); }
      if ((e.ctrlKey || e.metaKey) && !e.altKey && /^[fh]$/i.test(e.key)) { e.preventDefault(); setEditing(false); return setFinding(true); }
      if (e.key === 'Escape' && editing) { setEditing(false); return; }
      if (typing() || document.querySelector('.dialog')) return;
      const k = e.key.toLowerCase();
      if (ctrl && k === 'z') { e.preventDefault(); return e.shiftKey ? travel(redo, undo) : travel(undo, redo); }
      if (ctrl && k === 'y') { e.preventDefault(); return travel(redo, undo); }
      if (ctrl && k === 'd') { e.preventDefault(); if (sel) addAll(group.map((x) => dup(x))); else dupSlide(); return; }
      if (ctrl && k === 'a' && slide.els.length) { e.preventDefault(); setSel(slide.els[0].id); setExtra(slide.els.slice(1).map((x) => x.id)); return; }
      if (sel) {
        if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); return remove(); }
        const m = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as Record<string, number[]>)[e.key];
        if (m) { e.preventDefault(); const s = e.shiftKey ? 10 : 2; return patchAll((q) => ({ x: q.x + m[0] * s, y: q.y + m[1] * s }), 'nudge' + sel.id); }
        if (e.key === 'Escape') return select(null);
        if (e.key === 'Enter' && canText(sel)) { e.preventDefault(); return setEditing(true); }
        if (e.key === 'Enter' && sel.type === 'chart') { e.preventDefault(); return void changeChart(sel); }
      } else {
        if (['ArrowDown', 'ArrowRight', 'PageDown'].includes(e.key) && i < d.slides.length - 1) { e.preventDefault(); goto(i + 1); }
        if (['ArrowUp', 'ArrowLeft', 'PageUp'].includes(e.key) && i > 0) { e.preventDefault(); goto(i - 1); }
        if (e.key === 'Delete') delSlide();
      }
    };
    const copy = (e: ClipboardEvent) => { if (typing() || !sel) return; e.preventDefault(); copied = { els: group, from: slide.id }; e.clipboardData!.setData('text/plain', group.map(words).join('\n')); if (e.type === 'cut') remove(); };
    const paste = (e: ClipboardEvent) => {
      if (typing()) return;
      const f = [...(e.clipboardData?.files ?? [])].find((x) => x.type.startsWith('image/')), t = e.clipboardData?.getData('text/plain') ?? '';
      e.preventDefault();
      if (f) return void readImage(f).then(addImage);
      if (copied && t === copied.els.map(words).join('\n')) { const from = copied.from; return addAll(copied.els.map((x) => dup(x, from))); }
      if (t.trim()) add(textEl(d.w * 0.2, d.h * 0.35, d.w * 0.6, 60, 24, { doc: { type: 'doc', content: t.trim().split(/\r?\n/).map((l) => ({ type: 'paragraph', ...(l ? { content: [{ type: 'text', text: l, marks: [{ type: 'textStyle', attrs: { fontSize: '24pt' } }] }] } : {}) })) } }));
    };
    addEventListener('keydown', key); document.addEventListener('copy', copy); document.addEventListener('cut', copy); document.addEventListener('paste', paste);
    return () => { removeEventListener('keydown', key); document.removeEventListener('copy', copy); document.removeEventListener('cut', copy); document.removeEventListener('paste', paste); };
  });

  const shown = ghost ?? sel;
  return (
    <>
      <nav className="tools" aria-label="Formatting">
        <Pop icon={Plus} label="New slide" text="Slide">{(close) => ([['title', 'Title slide'], ['content', 'Title and text'], ['blank', 'Blank']] as const).map(([k, n]) => <Item key={k} onClick={() => { addSlide(k); close(); }}>{n}</Item>)}</Pop>
        <Pop icon={LayoutTemplate} label="This slide">
          {(close) => (
            <>
              <Item icon={Copy} onClick={() => { dupSlide(); close(); }}>Duplicate slide</Item>
              <Item icon={ChevronUp} disabled={i === 0} onClick={() => moveSlide(i, i - 1)}>Move earlier</Item>
              <Item icon={ChevronDown} disabled={i === d.slides.length - 1} onClick={() => moveSlide(i, i + 1)}>Move later</Item>
              <Item icon={Trash2} danger disabled={d.slides.length < 2} onClick={() => { delSlide(); close(); }}>Delete slide</Item>
              <Item icon={Hash} on={numbered} onClick={() => { numbers(); close(); }}>Slide numbers</Item>
              <h3>How it arrives</h3>
              <div className="row">{TRANSITIONS.map(([t, n]) => <Btn key={n} label={n} text on={slide.transition === t} onClick={() => setSlide({ ...slide, transition: t })} />)}</div>
              <Item onClick={() => { commit({ ...d, slides: d.slides.map((s) => ({ ...s, transition: slide.transition })) }); close(); }}>Use on every slide</Item>
              <h3>Background</h3>
              <Colors value={slide.bg} onPick={(c) => setSlide({ ...slide, bg: c ?? '#ffffff' }, 'bg' + slide.id)} />
              <Item onClick={() => { commit({ ...d, slides: d.slides.map((s) => ({ ...s, bg: slide.bg })) }); close(); }}>Use on every slide</Item>
            </>
          )}
        </Pop>
        <Sep />
        <Btn icon={Type} label="Add text" onClick={() => add(textEl(d.w * 0.3, d.h * 0.42, d.w * 0.4, 60, 24), true)} />
        <Pop icon={Shapes} label="Add shape">{(close) => SHAPES.map(([k, n, I]) => <Item key={k} icon={I} onClick={() => { close(); const size = k === 'line' ? mid(300, 0) : k === 'rightArrow' ? mid(240, 130) : mid(220, k === 'ellipse' ? 220 : 160); add({ id: uid(), type: 'shape', shape: k, ...size, ...(k === 'line' ? { stroke: '#2b6cb0', strokeW: 3 } : { fill: '#2b6cb0' }), anchor: 'middle', inset: [10, 5, 10, 5], doc: whiteText() }); }}>{n}</Item>)}</Pop>
        <Btn icon={ImageIcon} label="Add picture" onClick={async () => addImage(await pickImage())} />
        <Pop icon={Table2} label="Add table">{(close) => <TablePick onPick={(r, c) => { addTable(r, c); close(); }} />}</Pop>
        <ChartPop onPick={addChart} />
        {sel && !editing && (
          <>
            <Sep />
            {sel.type === 'shape' && sel.shape !== 'line' && <Pop icon={PaintBucket} label="Fill colour" swatch={sel.fill ?? 'transparent'}>{() => <Colors value={sel.fill} none="No fill" onPick={(c) => patch(sel.id, { fill: c ?? undefined }, 'fill' + sel.id)} />}</Pop>}
            {sel.type === 'shape' && (
              <Pop icon={Square} label="Outline" swatch={sel.stroke ?? 'transparent'}>
                {() => (<><Colors value={sel.stroke} none={sel.shape === 'line' ? undefined : 'No outline'} onPick={(c) => patch(sel.id, { stroke: c ?? undefined, strokeW: sel.strokeW ?? 2 }, 'line' + sel.id)} /><h3>Thickness</h3><div className="row">{[1, 2, 4, 8].map((n) => <Btn key={n} label={String(n)} text on={sel.strokeW === n} onClick={() => patch(sel.id, { strokeW: n, stroke: sel.stroke ?? '#000000' })} />)}</div></>)}
              </Pop>
            )}
            {sel.type === 'shape' && sel.shape !== 'line' && <Pop icon={AlignVerticalJustifyCenter} label="Text position">{(close) => (['top', 'middle', 'bottom'] as const).map((a) => <Item key={a} on={(sel.anchor ?? 'top') === a} onClick={() => { patch(sel.id, { anchor: a }); close(); }}>{a[0].toUpperCase() + a.slice(1)}</Item>)}</Pop>}
            {sel.type === 'chart' && <EditChartBtn onClick={() => changeChart(sel)} />}
            <Pop icon={Layers} label="Arrange">
              {(close) => { const go = (f: () => void) => () => { f(); close(); }; return (
                <>
                  <Item icon={ArrowUpToLine} onClick={go(() => order('front'))}>Bring to front</Item><Item icon={ArrowUp} onClick={() => order(1)}>Forward one</Item>
                  <Item icon={ArrowDown} onClick={() => order(-1)}>Back one</Item><Item icon={ArrowDownToLine} onClick={go(() => order('back'))}>Send to back</Item>
                  <h3>{group.length > 1 ? 'Line up together' : 'Line up on the slide'}</h3>
                  <div className="row"><Btn icon={AlignStartVertical} label="Left edges" onClick={() => align('x', 0)} /><Btn icon={AlignCenterVertical} label="Centres, side to side" onClick={() => align('x', 0.5)} /><Btn icon={AlignEndVertical} label="Right edges" onClick={() => align('x', 1)} /><Btn icon={AlignStartHorizontal} label="Top edges" onClick={() => align('y', 0)} /><Btn icon={AlignCenterHorizontal} label="Middles, top to bottom" onClick={() => align('y', 0.5)} /><Btn icon={AlignEndHorizontal} label="Bottom edges" onClick={() => align('y', 1)} /></div>
                  {group.length > 2 ? <><Item onClick={go(() => spread('x'))}>Space out evenly across</Item><Item onClick={go(() => spread('y'))}>Space out evenly down</Item></> : slide.els.length > 1 && group.length < 2 && <Item onClick={() => { setSel(slide.els[0].id); setExtra(slide.els.slice(1).map((x) => x.id)); close(); }}>Select everything <small>Shift+click for some</small></Item>}
                </>
              ); }}
            </Pop>
            <Btn icon={Copy} label="Duplicate" onClick={() => addAll(group.map((x) => dup(x)))} />
            <Btn icon={Trash2} label="Delete" onClick={remove} />
          </>
        )}
        {editing && ed && sel && <><Sep /><TextTools ed={ed} base={SLIDE_DEFAULTS} /></>}
        <span className="grow" />
        <Btn icon={Search} label="Find and replace" on={finding} onClick={() => { setEditing(false); setFinding(!finding); }} />
        <Btn icon={NotebookPen} label="Speaker notes" on={noting} onClick={() => setNoting(!noting)} />
        <Btn icon={Presentation} label="Presenter view with notes and timer" onClick={startPresenter} />
        <Btn icon={Play} label="Present" text className="present-btn" onClick={() => setPresent(true)} />
      </nav>
      {finding && <FindBar onClose={() => setFinding(false)} f={{ count: hits.length, at: hitNow, find: (t, exact) => { const re = t ? matcher(t, exact) : null; setQuery(re); if (re) { const l = findSlides(now.current, re); showHit(l, Math.max(0, l.findIndex((h) => h.slide >= i))); } }, step: (n) => hits.length && showHit(hits, (hitNow + n + hits.length) % hits.length), replace: (by) => { const h = hits[hitNow], n = replaceSlides(d, [h], by), l = findSlides(n, query); const k = l.findIndex((x) => x.slide > h.slide || (x.slide === h.slide && (x.el !== h.el ? slide.els.findIndex((e) => e.id === x.el) > slide.els.findIndex((e) => e.id === h.el) : x.block > h.block || (x.block === h.block && x.from >= h.from + by.length)))); commit(n); showHit(l, Math.max(0, k)); }, replaceAll: (by) => { const n = hits.length; commit(replaceSlides(d, hits, by)); void tell(`${n} ${n === 1 ? 'place' : 'places'} changed`); } }} />}
      <div className="deck">
        <div className="strip" role="listbox" aria-label="Slides">
          {d.slides.map((s, k) => (
            <button key={s.id} type="button" role="option" aria-selected={k === i} aria-label={`Slide ${k + 1}`} className={k === i ? 'on' : ''} draggable onDragStart={(e) => e.dataTransfer.setData('text/slide', String(k))} onDragOver={(e) => e.preventDefault()} onDrop={(e) => { const f = e.dataTransfer.getData('text/slide'); if (f) moveSlide(+f, k); }} onClick={() => goto(k)}>
              <small>{k + 1}</small><SlideView slide={s} n={k + 1} w={d.w} h={d.h} scale={Math.min(150 / d.w, 100 / d.h)} />
            </button>
          ))}
          <button type="button" className="plus" aria-label="New slide" onClick={() => addSlide('content')}><Plus size={20} /></button>
        </div>
        <div className="stagecol">
        <div ref={stage} className="stage" onPointerDown={(e) => { if (!(e.target as HTMLElement).closest('.el, .box')) select(null); }}>
          <div className="slide-frame shadow" style={{ width: d.w * scale, height: d.h * scale }}>
            <div ref={surface} className="slide" style={{ width: d.w, height: d.h, background: slide.bg, counterReset: `slide ${i + 1}`, transform: `scale(${scale})` }}>
              {slide.decor?.map((e) => <div key={e.id} className="el decor" style={place(e)}><Body e={e} /></div>)}
              {slide.els.map((o) => {
                const lead = ghost && group.length > 1 && group.includes(o) ? slide.els.find((x) => x.id === ghost.id) : undefined, e = ghost?.id === o.id ? ghost : lead ? { ...o, x: o.x + ghost!.x - lead.x, y: o.y + ghost!.y - lead.y } : o, open = editing && o.id === selId && canText(o);
                return (
                  <div key={slide.id + e.id} className={`el ${e.shape === 'line' ? 'is-line' : ''} ${open ? 'open' : ''}`} style={place(e)} onPointerDown={open ? undefined : (x) => drag(x, o, 'move')} onDoubleClick={() => o.type === 'chart' ? changeChart(o) : canText(o) && (select(o.id), setEditing(true))} onClick={open ? (x) => linkClick(x) : (x) => x.preventDefault()}>
                    <Body e={e} text={!open} />
                    {open && <TextEdit key={o.id} el={o} onEd={setEd} onDoc={(doc) => patch(o.id, { doc }, 'text' + o.id)} />}
                    {!open && e.label && e.type === 'shape' && !plainText(e.doc).trim() && <div className="hint" style={textCss(e)}><span style={{ textAlign: e.doc?.content?.[0]?.attrs?.textAlign ?? 'left', fontSize: (e.doc?.content?.[0]?.attrs?.fontSize ?? 18) + 'pt' }}>{e.label}</span></div>}
                  </div>
                );
              })}
              {guides.x != null && <i className="guide" style={{ left: guides.x, top: 0, height: d.h, width: 1 / scale }} />}
              {guides.y != null && <i className="guide" style={{ top: guides.y, left: 0, width: d.w, height: 1 / scale }} />}
              {!ghost && group.length > 1 && group.map((e) => e !== sel && <div key={e.id} className="box thin" style={{ ...place(e), ['--k' as any]: 1 / scale }} />)}
              {shown && (
                <div className={`box ${editing || group.length > 1 ? 'thin' : ''}`} style={{ ...place(shown), ['--k' as any]: 1 / scale }}>
                  {!editing && group.length < 2 && HANDLES.filter((h) => (shown.shape === 'line' ? h === 'se' || h === 'nw' : h.length > 1 || (h === 'n' || h === 's' ? shown.h : shown.w) * scale > 56)).map((h) => <i key={h} className={'h ' + h} onPointerDown={(e) => drag(e, sel!, h)} />)}
                  {!editing && group.length < 2 && shown.type !== 'table' && shown.type !== 'chart' && shown.shape !== 'line' && <i className="h rot" onPointerDown={(e) => drag(e, sel!, 'rot')} />}
                </div>
              )}
            </div>
          </div>
        </div>
        {noting && <textarea className="notes" aria-label="Speaker notes" placeholder="Notes for this slide. Only you see them, in presenter view." value={slide.notes ?? ''} onChange={(e) => setSlide({ ...slide, notes: e.target.value || undefined }, 'notes' + slide.id)} />}
        </div>
      </div>
      {presenter && <Presenter d={d} start={i} audience={presenter.win} onEnd={(k) => { setPresenter(null); goto(k); }} />}
      {present && <Present d={d} start={i} onEnd={(k) => { setPresent(false); goto(k); }} />}
    </>
  );
}
const whiteText = (): Node => ({ type: 'doc', content: [{ type: 'paragraph', attrs: { textAlign: 'center' } }] });

function TextEdit({ el, onEd, onDoc }: { el: SlideEl; onEd: (e: Editor | null) => void; onDoc: (d: Node) => void }) {
  const cb = useRef(onDoc); cb.current = onDoc;
  const first = el.doc?.content?.[0], hinted = first?.attrs?.fontSize, blank = !plainText(el.doc).trim();
  const ed = useEditor({
    extensions, content: el.doc as any, autofocus: 'end', shouldRerenderOnTransaction: false,
    editorProps: { attributes: { 'aria-label': 'Slide text' } },
    onCreate: ({ editor }) => {
      if (!blank || el.type === 'table') return;
      // Empty boxes remember the size their text should have; typing starts with it.
      const c = editor.chain().setTextSelection(1);
      if (hinted) c.setFontSize(hinted + 'pt');
      if (el.fill && dark(el.fill)) c.setColor('#ffffff');
      c.run();
    },
    onUpdate: ({ editor }) => cb.current(editor.getJSON() as any),
  });
  useEffect(() => { onEd(ed); return () => onEd(null); }, [ed]);
  // Tiptap's autofocus waits a frame, long enough to lose the first key typed.
  useLayoutEffect(() => { ed.view.dom.focus({ preventScroll: true }); }, [ed]);
  return <div className={`rich slide-text ${el.type === 'table' ? 'table' : ''}`} style={el.type === 'table' ? undefined : textCss(el)} onPointerDown={(e) => { e.stopPropagation(); if (e.target === e.currentTarget) { e.preventDefault(); ed.commands.focus('end'); } }}><EditorContent editor={ed} /></div>;
}
const dark = (c: string) => { const m = /#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(c); return !!m && parseInt(m[1], 16) * 0.3 + parseInt(m[2], 16) * 0.59 + parseInt(m[3], 16) * 0.11 < 150; };
