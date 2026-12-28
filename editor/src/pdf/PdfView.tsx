import { ArrowLeft, ChevronDown, ChevronUp, Minus, PenLine, Plus, Save, Search, X } from 'lucide-react';
import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { host } from '../app/host';
import { Btn, Sep } from '../app/ui';
import { safeHref } from '../formats/rich';
import { rectOn, type Pdf } from './lib';

interface Hit { page: number; from: number; to: number }
interface Size { w: number; h: number }
interface Link { x: number; y: number; w: number; h: number; url?: string; dest?: any }
const PX = 96 / 72, GAP = 12;
const fold = (s: string) => { const l = s.toLowerCase(); return l.length === s.length ? l : s; };
/** The words of a page as one string. Must join pieces exactly as `Page` finds them again. */
const joined = (items: any[]) => items.filter((i) => i.str !== undefined).map((i) => i.str + (i.hasEOL ? ' ' : ''));

const Page = memo(function Page({ pdf, n, size, scale, hits, hit, setSize, go }: { pdf: Pdf; n: number; size: Size; scale: number; hits: Hit[] | undefined; hit: Hit | null; setSize: (n: number, s: Size) => void; go: (dest: any) => void }) {
  const box = useRef<HTMLDivElement>(null), paper = useRef<HTMLDivElement>(null), words = useRef<HTMLDivElement>(null);
  const [near, setNear] = useState(n === 1), [links, setLinks] = useState<Link[]>([]), [text, setText] = useState<{ divs: HTMLElement[]; strs: string[] } | null>(null);
  const [marks, setMarks] = useState<{ x: number; y: number; w: number; h: number; on: boolean }[]>([]);
  // Only pages on or near the screen are drawn; the rest would use up a phone's memory.
  useEffect(() => { const o = new IntersectionObserver(([e]) => setNear(e.isIntersecting), { root: box.current!.closest('.pdf-scroll'), rootMargin: '100% 0px' }); o.observe(box.current!); return () => o.disconnect(); }, []);
  useEffect(() => {
    if (!near) { paper.current!.replaceChildren(); return; }
    let task: any, dead = false;
    const draw = async () => {
      const page = await pdf.doc.getPage(n), one = page.getViewport({ scale: 1 });
      if (dead) return;
      setSize(n, { w: one.width, h: one.height });
      const dpr = Math.min(3, window.devicePixelRatio || 1), k = Math.min(scale * dpr, Math.sqrt(16e6 / (one.width * one.height))), viewport = page.getViewport({ scale: k }), canvas = document.createElement('canvas');
      canvas.width = Math.floor(viewport.width); canvas.height = Math.floor(viewport.height);
      task = page.render({ canvas, viewport });
      await task.promise;
      if (!dead) paper.current?.replaceChildren(canvas);
    };
    // While zooming, the old picture is stretched until the fingers rest.
    const wait = setTimeout(() => draw().catch((e) => { if (!dead) console.error(e); }), paper.current!.firstChild ? 120 : 0);
    return () => { dead = true; clearTimeout(wait); task?.cancel(); };
  }, [near, scale, pdf, n, setSize]);
  useEffect(() => {
    if (!near) return;
    let dead = false, layer: any;
    const el = words.current!;
    (async () => {
      const page = await pdf.doc.getPage(n), viewport = page.getViewport({ scale: 1 }), [content, notes] = await Promise.all([page.getTextContent(), page.getAnnotations()]);
      if (dead) return;
      layer = new pdf.lib.TextLayer({ textContentSource: content, container: el, viewport } as any);
      await layer.render();
      if (dead) return;
      setText({ divs: layer.textDivs, strs: joined(content.items) });
      setLinks(notes.filter((a: any) => a.subtype === 'Link' && (a.dest || (a.url && safeHref(a.url)))).map((a: any) => { const q = rectOn(viewport, a.rect), { width: w, height: h } = viewport; return { x: (q.x / w) * 100, y: (q.y / h) * 100, w: ((q.r - q.x) / w) * 100, h: ((q.b - q.y) / h) * 100, url: a.url, dest: a.dest }; }));
    })().catch((e) => { if (!dead) console.error(e); });
    return () => { dead = true; layer?.cancel(); el.replaceChildren(); setText(null); setLinks([]); };
  }, [near, pdf, n]);
  useEffect(() => {
    if (!text || !hits?.length) return setMarks([]);
    const o = box.current!.getBoundingClientRect(), out: typeof marks = [];
    let at = 0;
    text.strs.forEach((s, i) => {
      const a = at, node = text.divs[i]?.firstChild; at += s.length;
      if (!node) return;
      for (const h of hits) if (h.from < at && h.to > a) {
        const r = document.createRange(), len = node.textContent!.length;
        r.setStart(node, Math.min(len, Math.max(0, h.from - a))); r.setEnd(node, Math.min(len, h.to - a));
        const q = r.getBoundingClientRect();
        if (q.width) out.push({ x: ((q.left - o.left) / o.width) * 100, y: ((q.top - o.top) / o.height) * 100, w: (q.width / o.width) * 100, h: (q.height / o.height) * 100, on: h === hit });
      }
    });
    setMarks(out);
  }, [text, hits, hit]);
  const on = marks.find((m) => m.on);
  useEffect(() => { if (on) box.current!.querySelector('.hit.on')?.scrollIntoView({ block: 'center', inline: 'nearest' }); }, [hit, !!on]);
  return (
    <div ref={box} className="pdf-page" data-page={n} style={{ width: size.w * scale, height: size.h * scale, '--total-scale-factor': scale } as React.CSSProperties}>
      <div ref={paper} className="pdf-paper" role="img" aria-label={`Page ${n}`} />
      {marks.map((m, i) => <i key={i} className={`hit ${m.on ? 'on' : ''}`} style={{ left: m.x + '%', top: m.y + '%', width: m.w + '%', height: m.h + '%' }} />)}
      <div ref={words} className="textLayer" />
      {links.map((l, i) => <a key={i} href={l.url ?? '#'} title={l.url} aria-label={l.url ?? 'Go to page'} style={{ left: l.x + '%', top: l.y + '%', width: l.w + '%', height: l.h + '%' }} onClick={(e) => { e.preventDefault(); l.url ? host.openExternal(l.url) : go(l.dest); }} />)}
    </div>
  );
});

export default function PdfView({ pdf, onHome, onSave, onEdit }: { pdf: Pdf; onHome: () => void; onSave: () => void; onEdit: () => void }) {
  const count = pdf.doc.numPages, box = useRef<HTMLDivElement>(null), inner = useRef<HTMLDivElement>(null), field = useRef<HTMLInputElement>(null);
  const [sizes, setSizes] = useState<Record<number, Size>>({}), [width, setWidth] = useState(0), [zoom, setZoom] = useState(1), [at, setAt] = useState(1), [typed, setTyped] = useState<string | null>(null);
  const [finding, setFinding] = useState(false), [query, setQuery] = useState(''), [hits, setHits] = useState<Hit[]>([]), [cur, setCur] = useState(0), [looked, setLooked] = useState(false);
  const first = sizes[1] ?? { w: 595, h: 842 };
  // Fill a phone's width; on a big screen stop at a comfortable reading size.
  const fit = width ? Math.min((width - 2 * GAP) / first.w, 1.25 * PX) : 1, scale = fit * zoom;
  const setSize = useCallback((n: number, s: Size) => setSizes((o) => (o[n]?.w === s.w && o[n]?.h === s.h ? o : { ...o, [n]: s })), []);
  useLayoutEffect(() => { const o = new ResizeObserver(([e]) => setWidth(e.contentRect.width)); o.observe(box.current!); return () => o.disconnect(); }, []);

  // Zooming keeps the spot under the fingers (or the middle of the screen) where it is.
  const anchor = useRef<{ el: Element; fx: number; fy: number; x: number; y: number } | null>(null), live = useRef({ zoom, fit });
  live.current = { zoom, fit };
  const zoomTo = useCallback((z: number, x?: number, y?: number) => {
    const b = box.current!.getBoundingClientRect(), px = x ?? b.left + b.width / 2, py = y ?? b.top + b.height / 2, { fit: f, zoom: old } = live.current;
    const el = [...inner.current!.children].find((c) => c.getBoundingClientRect().bottom + GAP > py) ?? inner.current!.lastElementChild!, r = el.getBoundingClientRect();
    const next = Math.min((5 * PX) / f, Math.max((0.25 * PX) / f, z));
    if (Math.abs(next - old) < 0.001) return;
    anchor.current = { el, fx: (px - r.left) / r.width, fy: (py - r.top) / r.height, x: px, y: py };
    setZoom(next);
  }, []);
  useLayoutEffect(() => {
    const a = anchor.current; anchor.current = null;
    if (!a) return;
    const r = a.el.getBoundingClientRect();
    box.current!.scrollLeft += r.left + a.fx * r.width - a.x; box.current!.scrollTop += r.top + a.fy * r.height - a.y;
  }, [zoom]);
  useEffect(() => {
    const b = box.current!, el = inner.current!;
    let pinch: { d: number; x: number; y: number; k: number } | null = null;
    const span = (t: TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    const start = (e: TouchEvent) => {
      if (e.touches.length !== 2) return;
      const x = (e.touches[0].clientX + e.touches[1].clientX) / 2, y = (e.touches[0].clientY + e.touches[1].clientY) / 2, r = el.getBoundingClientRect();
      pinch = { d: span(e.touches), x, y, k: 1 };
      el.style.transformOrigin = `${x - r.left}px ${y - r.top}px`;
    };
    const move = (e: TouchEvent) => { if (!pinch || e.touches.length !== 2) return; e.preventDefault(); pinch.k = span(e.touches) / pinch.d; el.style.transform = `scale(${pinch.k})`; };
    const end = () => { if (!pinch) return; const { k, x, y } = pinch; pinch = null; el.style.transform = ''; zoomTo(live.current.zoom * k, x, y); };
    const wheel = (e: WheelEvent) => { if (!e.ctrlKey && !e.metaKey) return; e.preventDefault(); zoomTo(live.current.zoom * Math.exp(-e.deltaY / 300), e.clientX, e.clientY); };
    b.addEventListener('touchstart', start, { passive: true }); b.addEventListener('touchmove', move, { passive: false }); b.addEventListener('touchend', end); b.addEventListener('touchcancel', end); b.addEventListener('wheel', wheel, { passive: false });
    return () => { b.removeEventListener('touchstart', start); b.removeEventListener('touchmove', move); b.removeEventListener('touchend', end); b.removeEventListener('touchcancel', end); b.removeEventListener('wheel', wheel); };
  }, [zoomTo]);

  const scrolled = () => {
    const b = box.current!, mid = b.scrollTop + b.clientHeight / 2, all = inner.current!.children as HTMLCollectionOf<HTMLElement>;
    let lo = 0, hi = all.length - 1;
    while (lo < hi) { const m = (lo + hi + 1) >> 1; if (all[m].offsetTop <= mid) lo = m; else hi = m - 1; }
    setAt(lo + 1);
  };
  const toPage = useCallback((n: number) => { inner.current!.children[Math.min(count, Math.max(1, n)) - 1]?.scrollIntoView({ block: 'start' }); }, [count]);
  const go = useCallback(async (dest: any) => {
    const d = typeof dest === 'string' ? await pdf.doc.getDestination(dest) : dest;
    if (d) toPage((typeof d[0] === 'number' ? d[0] : await pdf.doc.getPageIndex(d[0]).catch(() => 0)) + 1);
  }, [pdf, toPage]);

  const texts = useRef<string[]>([]);
  const atRef = useRef(at); atRef.current = at;
  useEffect(() => {
    const q = fold(query.trim().replace(/\s+/g, ' '));
    setLooked(false); setCur(0);
    if (!finding || !q) { setHits([]); return; }
    let dead = false;
    const t = setTimeout(async () => {
      const out: Hit[] = [];
      for (let n = 1; n <= count; n++) {
        texts.current[n] ??= fold(joined((await (await pdf.doc.getPage(n)).getTextContent()).items).join(''));
        if (dead) return;
        for (let i = texts.current[n].indexOf(q); i >= 0; i = texts.current[n].indexOf(q, i + q.length)) out.push({ page: n, from: i, to: i + q.length });
      }
      const from = out.findIndex((h) => h.page >= atRef.current);
      setHits(out); setCur(Math.max(0, from)); setLooked(true);
    }, 200);
    return () => { dead = true; clearTimeout(t); };
  }, [query, finding, pdf, count]);
  const byPage = useMemo(() => { const m = new Map<number, Hit[]>(); for (const h of hits) m.set(h.page, [...(m.get(h.page) ?? []), h]); return m; }, [hits]);
  const hit = hits[cur] ?? null;
  // The page scrolls to the exact word once it is drawn.
  useEffect(() => { if (hit && Math.abs(hit.page - atRef.current) > 1) toPage(hit.page); }, [hit, toPage]);
  const step = (d: number) => hits.length && setCur((c) => (c + d + hits.length) % hits.length);
  const find = () => { setFinding(true); setTimeout(() => field.current?.select(), 0); };
  useEffect(() => {
    const key = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); find(); }
      if (e.key === 'Escape') setFinding(false);
    };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, []);

  const jump = () => { const n = parseInt(typed ?? '', 10); setTyped(null); if (n) toPage(n); };
  return (
    <div className="app">
      <header className="top">
        <Btn icon={ArrowLeft} label="Home" onClick={onHome} />
        <span className="name pdf-name" title={pdf.name}>{pdf.name}</span>
        <span className="ext pdf-ext">.pdf</span>
        <span className="grow" />
        <button type="button" className="big save" aria-label="Save a copy" onClick={onSave}><Save size={16} /><span>Save a copy</span></button>
        <button type="button" className="big primary" onClick={onEdit}><PenLine size={16} /> Edit as document</button>
      </header>
      <nav className="tools" aria-label="Reading">
        {finding ? (
          <>
            <input ref={field} className="pdf-find" type="search" aria-label="Find in this PDF" placeholder="Find" value={query} onChange={(e) => setQuery(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); step(e.shiftKey ? -1 : 1); } }} />
            <span className="pdf-count" role="status">{hits.length ? `${cur + 1} of ${hits.length}` : looked ? 'Not found' : ''}</span>
            <Btn icon={ChevronUp} label="Previous" disabled={!hits.length} onClick={() => step(-1)} />
            <Btn icon={ChevronDown} label="Next" disabled={!hits.length} onClick={() => step(1)} />
            <Btn icon={X} label="Close search" onClick={() => setFinding(false)} />
          </>
        ) : (
          <>
            <Btn icon={Search} label="Find" onClick={find} />
            <Sep />
            <Btn icon={Minus} label="Zoom out" onClick={() => zoomTo(zoom / 1.25)} />
            <button type="button" className="btn pdf-zoom" title="Fit the screen" onClick={() => zoomTo(1)}>{Math.round((scale / PX) * 100)}%</button>
            <Btn icon={Plus} label="Zoom in" onClick={() => zoomTo(zoom * 1.25)} />
            <Sep />
            <input className="pdf-at" inputMode="numeric" aria-label="Page" value={typed ?? at} onFocus={(e) => e.target.select()} onChange={(e) => setTyped(e.target.value.replace(/\D/g, ''))} onBlur={jump} onKeyDown={(e) => e.key === 'Enter' && e.currentTarget.blur()} />
            <span className="pdf-count">of {count}</span>
          </>
        )}
      </nav>
      <div className="pdf-scroll" ref={box} onScroll={scrolled} tabIndex={0} aria-label="Pages">
        <div className="pdf-pages" ref={inner}>
          {Array.from({ length: count }, (_, i) => <Page key={i} pdf={pdf} n={i + 1} size={sizes[i + 1] ?? first} scale={scale} hits={byPage.get(i + 1)} hit={hit?.page === i + 1 ? hit : null} setSize={setSize} go={go} />)}
        </div>
      </div>
    </div>
  );
}
