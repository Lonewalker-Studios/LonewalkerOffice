import { ChevronLeft, ChevronRight, RotateCcw, X } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { host } from '../app/host';
import { Btn } from '../app/ui';
import { linkClick } from '../doc/DocEditor';
import type { SlidesData } from '../types';
import { SlideView } from './SlideView';

const NEXT = ['ArrowRight', 'ArrowDown', ' ', 'Enter', 'PageDown'], BACK = ['ArrowLeft', 'ArrowUp', 'Backspace', 'PageUp'];

/** The slide on show, arriving over the one before it. */
function Show({ d, k, w, h }: { d: SlidesData; k: number; w: number; h: number }) {
  const was = useRef(k), from = useRef<number | null>(null);
  if (was.current !== k) { from.current = k > was.current ? was.current : null; was.current = k; }
  const scale = Math.min(w / d.w, h / d.h), s = d.slides[k], t = from.current == null ? undefined : s.transition, old = t ? d.slides[from.current!] : null;
  return (
    <div className="show" style={{ width: d.w * scale, height: d.h * scale }}>
      {old && <div key={'o' + k} className={`out-${t}`}><SlideView slide={old} n={from.current! + 1} w={d.w} h={d.h} scale={scale} /></div>}
      <div key={k} className={t ? `in-${t}` : ''}><SlideView slide={s} n={k + 1} w={d.w} h={d.h} scale={scale} /></div>
    </div>
  );
}

export function Present({ d, start, onEnd }: { d: SlidesData; start: number; onEnd: (at: number) => void }) {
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
      if (NEXT.includes(e.key)) { e.preventDefault(); step(1); }
      else if (BACK.includes(e.key)) { e.preventDefault(); step(-1); }
      else if (e.key === 'Escape') onEnd(cur.current);
    };
    addEventListener('resize', rs); document.addEventListener('fullscreenchange', fs); document.addEventListener('keydown', key);
    return () => { removeEventListener('resize', rs); document.removeEventListener('fullscreenchange', fs); document.removeEventListener('keydown', key); if (document.fullscreenElement) document.exitFullscreen().catch(() => {}); };
  }, []);
  return (
    <div ref={box} className="present" tabIndex={-1} role="dialog" aria-label={`Slide ${k + 1} of ${d.slides.length}`} onPointerDown={(e) => { x0.current = e.clientX; swiped.current = false; }} onPointerUp={(e) => { const m = e.clientX - (x0.current ?? e.clientX); if (Math.abs(m) > 50) { swiped.current = true; step(m < 0 ? 1 : -1); } }} onClick={(e) => { linkClick(e, true); if (!swiped.current && !(e.target as HTMLElement).closest('a')) step(e.clientX < innerWidth * 0.25 ? -1 : 1); }}>
      <Show d={d} k={k} w={size.w} h={size.h} />
      <button type="button" className="end" onClick={(e) => { e.stopPropagation(); onEnd(k); }}>End</button>
    </div>
  );
}

/** A window for the audience. The PC app puts it on the second screen when there is one. Call it from a click. */
export function openAudience(): Window | null {
  if (host.kind === 'mobile') return null;
  const w = window.open('', 'lonewalker-show', 'popup,width=960,height=540');
  if (!w) return null;
  w.document.title = 'Slides';
  w.document.body.replaceChildren();
  w.document.head.replaceChildren(...[...document.querySelectorAll('style')].map((s) => w.document.importNode(s, true)));
  return w;
}
function Audience({ win, d, k, onStep }: { win: Window; d: SlidesData; k: number; onStep: (n: 1 | -1) => void }) {
  const [size, setSize] = useState({ w: win.innerWidth, h: win.innerHeight });
  useEffect(() => { const f = () => setSize({ w: win.innerWidth, h: win.innerHeight }); win.addEventListener('resize', f); f(); return () => win.removeEventListener('resize', f); }, [win]);
  return createPortal(<div className="present" onClick={() => onStep(1)}><Show d={d} k={k} w={size.w} h={size.h} /></div>, win.document.body);
}
const clock = (s: number) => [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60].filter((x, i) => i || x).map((x, i) => (i ? String(x).padStart(2, '0') : x)).join(':');

/** What the speaker sees: this slide, the next one, notes and the time. */
export function Presenter({ d, start, audience, onEnd }: { d: SlidesData; start: number; audience: Window | null; onEnd: (at: number) => void }) {
  const [k, setK] = useState(start), [win, setWin] = useState(audience), [t0, setT0] = useState(Date.now()), [now, setNow] = useState(Date.now()), [size, setSize] = useState({ a: 480, b: 240 });
  const cur = useRef(k), main = useRef<HTMLDivElement>(null), side = useRef<HTMLDivElement>(null);
  cur.current = k;
  const step = (n: number) => setK(Math.max(0, Math.min(d.slides.length - 1, cur.current + n)));
  useEffect(() => { const i = setInterval(() => setNow(Date.now()), 500); return () => clearInterval(i); }, []);
  useEffect(() => {
    const o = new ResizeObserver(() => { const m = main.current!, s = side.current!; setSize({ a: Math.min(m.clientWidth, (m.clientHeight * d.w) / d.h), b: Math.min(s.clientWidth, 420) }); });
    o.observe(main.current!); o.observe(side.current!);
    return () => o.disconnect();
  }, []);
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if ((e.target as HTMLElement | null)?.closest?.('button') && (e.key === ' ' || e.key === 'Enter')) return;
      if (NEXT.includes(e.key)) { e.preventDefault(); step(1); }
      else if (BACK.includes(e.key)) { e.preventDefault(); step(-1); }
      else if (e.key === 'Escape') onEnd(cur.current);
    };
    const gone = () => setWin(null);
    document.addEventListener('keydown', key); audience?.document.addEventListener('keydown', key); audience?.addEventListener('pagehide', gone);
    return () => { document.removeEventListener('keydown', key); audience?.removeEventListener('pagehide', gone); audience?.close(); };
  }, []);
  const s = d.slides[k], next = d.slides[k + 1];
  return (
    <div className="presenter" role="dialog" aria-label="Presenter view">
      <header>
        <b>{clock(Math.max(0, Math.floor((now - t0) / 1000)))}</b><Btn icon={RotateCcw} label="Start the timer again" onClick={() => { setT0(Date.now()); setNow(Date.now()); }} />
        <span>{new Date(now).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}</span>
        <span className="grow" />
        <Btn icon={ChevronLeft} label="Previous slide" disabled={k === 0} onClick={() => step(-1)} /><span aria-live="polite">{k + 1} of {d.slides.length}</span><Btn icon={ChevronRight} label="Next slide" disabled={!next} onClick={() => step(1)} />
        <button type="button" className="big" onClick={() => onEnd(k)}><X size={16} /> End</button>
      </header>
      <div ref={main} className="now" onClick={() => step(1)}><SlideView slide={s} n={k + 1} w={d.w} h={d.h} scale={size.a / d.w} /></div>
      <aside ref={side}>
        <small>{next ? 'Next' : 'This is the last slide'}</small>
        {next && <SlideView slide={next} n={k + 2} w={d.w} h={d.h} scale={size.b / d.w} />}
        <small>Notes</small>
        <p className="speech">{s.notes || 'No notes for this slide.'}</p>
      </aside>
      {win && <Audience win={win} d={d} k={k} onStep={step} />}
    </div>
  );
}
