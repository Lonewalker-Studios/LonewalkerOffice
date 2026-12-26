import { EditorContent, useEditor } from '@tiptap/react';
import type { Editor } from '@tiptap/react';
import { AlignVerticalJustifyCenter, ArrowDownToLine, ArrowUpToLine, ChevronDown, ChevronUp, Circle, Copy, Diamond, Image as ImageIcon, LayoutTemplate, MoveRight, PaintBucket, Play, Plus, Shapes, Slash, Square, SquareDashed, Table2, Trash2, Triangle, Type } from 'lucide-react';
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import type { EditorProps } from '../app/App';
import { Btn, Colors, Item, Pop, Sep } from '../app/ui';
import { ChartPop, EditChartBtn, editChart } from '../chart/ChartDialog';
import { chartLabel, sampleChart } from '../chart/model';
import { linkClick } from '../doc/DocEditor';
import { extensions } from '../doc/extensions';
import TextTools, { pickImage, readImage, TablePick } from '../doc/TextTools';
import { plainText } from '../formats/rich';
import { newSlide, SLIDE_DEFAULTS, textEl, uid, type Node, type ChartType, type ShapeKind, type Slide, type SlideEl, type SlidesData } from '../types';
import { Body, place, SlideView, textCss } from './SlideView';

const SHAPES: [ShapeKind, string, typeof Square][] = [['rect', 'Rectangle', Square], ['roundRect', 'Rounded', SquareDashed], ['ellipse', 'Circle', Circle], ['triangle', 'Triangle', Triangle], ['diamond', 'Diamond', Diamond], ['rightArrow', 'Arrow', MoveRight], ['line', 'Line', Slash]];
const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;
const canText = (e: SlideEl | undefined) => !!e && (e.type === 'table' || (e.type === 'shape' && e.shape !== 'line'));
const words = (e: SlideEl) => (e.chart ? chartLabel(e.chart) : plainText(e.doc)) || ' ';
let copied: { el: SlideEl; from: string } | null = null;

export default function SlidesEditor({ data, onChange, onApi }: EditorProps<SlidesData>) {
  const [d, setD] = useState(data);
  const [at, setAt] = useState(0);
  const [selId, setSel] = useState<string | null>(null);
  const [editing, setEditing] = useState(false);
  const [ed, setEd] = useState<Editor | null>(null);
  const [scale, setScale] = useState(0.5);
  const [ghost, setGhost] = useState<SlideEl | null>(null);
  const [guides, setGuides] = useState<{ x?: number; y?: number }>({});
  const [present, setPresent] = useState(false);
  const stage = useRef<HTMLDivElement>(null), surface = useRef<HTMLDivElement>(null);
  const undo = useRef<{ d: SlidesData; at: number }[]>([]), redo = useRef<{ d: SlidesData; at: number }[]>([]), lastTag = useRef('');
  const i = Math.min(at, d.slides.length - 1), slide = d.slides[i], sel = slide.els.find((e) => e.id === selId);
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
  const remove = () => { if (!sel) return; setSlide({ ...slide, els: slide.els.filter((e) => e.id !== sel.id) }); setSel(null); setEditing(false); };
  const dup = (e: SlideEl, from = slide.id): SlideEl | null => {
    // XML from another slide points at that slide's pictures, so only keep it within the same one.
    if (from !== slide.id) { if (e.type === 'raw') return null; const { raw: _r, part: _p, ...rest } = e; e = rest; }
    return { ...e, id: uid(), x: e.x + 20, y: e.y + 20 };
  };
  const order = (front: boolean) => { if (!sel) return; const rest = slide.els.filter((e) => e !== sel); setSlide({ ...slide, els: front ? [...rest, sel] : [sel, ...rest] }); };
  const select = (id: string | null) => { if (id !== selId) { setEditing(false); lastTag.current = ''; } setSel(id); };
  const goto = (k: number) => { setAt(k); select(null); };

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
    const was = selId === el.id;
    select(el.id);
    const sx = e.clientX, sy = e.clientY, box = surface.current!.getBoundingClientRect();
    let moved = false, n = el;
    const others = slide.els.filter((x) => x.id !== el.id), vx = [0, d.w / 2, d.w, ...others.flatMap((x) => [x.x, x.x + x.w / 2, x.x + x.w])], vy = [0, d.h / 2, d.h, ...others.flatMap((x) => [x.y, x.y + x.h / 2, x.y + x.h])];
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
      if (moved && m.type === 'pointerup') patch(el.id, { x: n.x, y: n.y, w: n.w, h: n.h, rot: n.rot });
      else if (!moved && h !== 'rot' && was && canText(el)) setEditing(true); // second click edits text
    };
    addEventListener('pointermove', move); addEventListener('pointerup', up); addEventListener('pointercancel', up);
  };

  useEffect(() => {
    if (present) return;
    const typing = () => { const a = document.activeElement as HTMLElement | null; return !!a && (a.isContentEditable || /INPUT|TEXTAREA/.test(a.tagName)); };
    const key = (e: KeyboardEvent) => {
      const ctrl = e.ctrlKey || e.metaKey;
      if (e.key === 'F5') { e.preventDefault(); return setPresent(true); }
      if (e.key === 'Escape' && editing) { setEditing(false); return; }
      if (typing() || document.querySelector('.dialog')) return;
      const k = e.key.toLowerCase();
      if (ctrl && k === 'z') { e.preventDefault(); return e.shiftKey ? travel(redo, undo) : travel(undo, redo); }
      if (ctrl && k === 'y') { e.preventDefault(); return travel(redo, undo); }
      if (ctrl && k === 'd') { e.preventDefault(); if (sel) { const c = dup(sel); if (c) add(c); } else dupSlide(); return; }
      if (sel) {
        if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); return remove(); }
        const m = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as Record<string, number[]>)[e.key];
        if (m) { e.preventDefault(); const s = e.shiftKey ? 10 : 2; return patch(sel.id, { x: sel.x + m[0] * s, y: sel.y + m[1] * s }, 'nudge' + sel.id); }
        if (e.key === 'Escape') return select(null);
        if (e.key === 'Enter' && canText(sel)) { e.preventDefault(); return setEditing(true); }
        if (e.key === 'Enter' && sel.type === 'chart') { e.preventDefault(); return void changeChart(sel); }
      } else {
        if (['ArrowDown', 'ArrowRight', 'PageDown'].includes(e.key) && i < d.slides.length - 1) { e.preventDefault(); goto(i + 1); }
        if (['ArrowUp', 'ArrowLeft', 'PageUp'].includes(e.key) && i > 0) { e.preventDefault(); goto(i - 1); }
        if (e.key === 'Delete') delSlide();
      }
    };
    const copy = (e: ClipboardEvent) => { if (typing() || !sel) return; e.preventDefault(); copied = { el: sel, from: slide.id }; e.clipboardData!.setData('text/plain', words(sel)); if (e.type === 'cut') remove(); };
    const paste = (e: ClipboardEvent) => {
      if (typing()) return;
      const f = [...(e.clipboardData?.files ?? [])].find((x) => x.type.startsWith('image/')), t = e.clipboardData?.getData('text/plain') ?? '';
      e.preventDefault();
      if (f) return void readImage(f).then(addImage);
      if (copied && t === words(copied.el)) { const c = dup(copied.el, copied.from); if (c) add(c); return; }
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
            <Btn icon={ArrowUpToLine} label="Bring to front" onClick={() => order(true)} />
            <Btn icon={ArrowDownToLine} label="Send to back" onClick={() => order(false)} />
            <Btn icon={Copy} label="Duplicate" onClick={() => { const c = dup(sel); if (c) add(c); }} />
            <Btn icon={Trash2} label="Delete" onClick={remove} />
          </>
        )}
        {editing && ed && sel && <><Sep /><TextTools ed={ed} base={SLIDE_DEFAULTS} /></>}
        <span className="grow" />
        <Btn icon={Play} label="Present" text className="present-btn" onClick={() => setPresent(true)} />
      </nav>
      <div className="deck">
        <div className="strip" role="listbox" aria-label="Slides">
          {d.slides.map((s, k) => (
            <button key={s.id} type="button" role="option" aria-selected={k === i} aria-label={`Slide ${k + 1}`} className={k === i ? 'on' : ''} draggable onDragStart={(e) => e.dataTransfer.setData('text/slide', String(k))} onDragOver={(e) => e.preventDefault()} onDrop={(e) => { const f = e.dataTransfer.getData('text/slide'); if (f) moveSlide(+f, k); }} onClick={() => goto(k)}>
              <small>{k + 1}</small><SlideView slide={s} w={d.w} h={d.h} scale={Math.min(150 / d.w, 100 / d.h)} />
            </button>
          ))}
          <button type="button" className="plus" aria-label="New slide" onClick={() => addSlide('content')}><Plus size={20} /></button>
        </div>
        <div ref={stage} className="stage" onPointerDown={(e) => { if (!(e.target as HTMLElement).closest('.el, .box')) select(null); }}>
          <div className="slide-frame shadow" style={{ width: d.w * scale, height: d.h * scale }}>
            <div ref={surface} className="slide" style={{ width: d.w, height: d.h, background: slide.bg, transform: `scale(${scale})` }}>
              {slide.decor?.map((e) => <div key={e.id} className="el decor" style={place(e)}><Body e={e} /></div>)}
              {slide.els.map((o) => {
                const e = ghost?.id === o.id ? ghost : o, open = editing && o.id === selId && canText(o);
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
              {shown && (
                <div className={`box ${editing ? 'thin' : ''}`} style={{ ...place(shown), ['--k' as any]: 1 / scale }}>
                  {!editing && HANDLES.filter((h) => (shown.shape === 'line' ? h === 'se' || h === 'nw' : h.length > 1 || (h === 'n' || h === 's' ? shown.h : shown.w) * scale > 56)).map((h) => <i key={h} className={'h ' + h} onPointerDown={(e) => drag(e, sel!, h)} />)}
                  {!editing && shown.type !== 'table' && shown.type !== 'chart' && shown.shape !== 'line' && <i className="h rot" onPointerDown={(e) => drag(e, sel!, 'rot')} />}
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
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

function Present({ d, start, onEnd }: { d: SlidesData; start: number; onEnd: (at: number) => void }) {
  const [k, setK] = useState(start), [size, setSize] = useState({ w: innerWidth, h: innerHeight });
  const box = useRef<HTMLDivElement>(null), cur = useRef(k), x0 = useRef<number | null>(null), swiped = useRef(false);
  cur.current = k;
  const step = (n: number) => { const t = cur.current + n; if (t >= d.slides.length) onEnd(d.slides.length - 1); else if (t >= 0) setK(t); };
  useEffect(() => {
    let full = false;
    box.current!.requestFullscreen?.().then(() => { full = true; }).catch(() => {});
    box.current!.focus();
    const rs = () => setSize({ w: innerWidth, h: innerHeight }), fs = () => { if (full && !document.fullscreenElement) onEnd(cur.current); };
    const key = (e: KeyboardEvent) => {
      if (['ArrowRight', 'ArrowDown', ' ', 'Enter', 'PageDown'].includes(e.key)) { e.preventDefault(); step(1); }
      else if (['ArrowLeft', 'ArrowUp', 'Backspace', 'PageUp'].includes(e.key)) { e.preventDefault(); step(-1); }
      else if (e.key === 'Escape') onEnd(cur.current);
    };
    addEventListener('resize', rs); document.addEventListener('fullscreenchange', fs); document.addEventListener('keydown', key);
    return () => { removeEventListener('resize', rs); document.removeEventListener('fullscreenchange', fs); document.removeEventListener('keydown', key); if (document.fullscreenElement) document.exitFullscreen().catch(() => {}); };
  }, []);
  return (
    <div ref={box} className="present" tabIndex={-1} role="dialog" aria-label={`Slide ${k + 1} of ${d.slides.length}`} onPointerDown={(e) => { x0.current = e.clientX; swiped.current = false; }} onPointerUp={(e) => { const m = e.clientX - (x0.current ?? e.clientX); if (Math.abs(m) > 50) { swiped.current = true; step(m < 0 ? 1 : -1); } }} onClick={(e) => { linkClick(e, true); if (!swiped.current && !(e.target as HTMLElement).closest('a')) step(e.clientX < innerWidth * 0.25 ? -1 : 1); }}>
      <SlideView slide={d.slides[k]} w={d.w} h={d.h} scale={Math.min(size.w / d.w, size.h / d.h)} />
      <button type="button" className="end" onClick={(e) => { e.stopPropagation(); onEnd(k); }}>End</button>
    </div>
  );
}
