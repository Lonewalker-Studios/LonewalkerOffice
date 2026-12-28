import { EditorContent, useEditor, useEditorState } from '@tiptap/react';
import { FileCog, ListTree, Search } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import type { EditorProps } from '../app/App';
import { host } from '../app/host';
import { FindBar, matcher } from '../app/FindBar';
import { Btn, Item, Pop, Sep, tell } from '../app/ui';
import { headings } from '../formats/docparts';
import { fontStack, safeHref } from '../formats/rich';
import type { DocData, PageSetup, Strip } from '../types';
import { extensions, goHeading } from './extensions';
import { findPlugin, found, replaceFind, setFind, stepFind } from './find';
import { askHeadFoot, editNote, type HeadFoot } from './insert';
import TextTools, { readImage } from './TextTools';

const SIZES: [string, number, number][] = [['A4', 595.3, 841.9], ['Letter', 612, 792], ['Legal', 612, 1008], ['A5', 419.5, 595.3], ['A3', 841.9, 1190.6]];
const MARGINS: [string, number][] = [['Normal', 72], ['Narrow', 36], ['Wide', 108]];

/** Follow links with Ctrl/Cmd+click; a plain click places the cursor. `plain` follows them on any click. */
export const linkClick = (e: React.MouseEvent, plain = false) => {
  const a = (e.target as HTMLElement).closest('a');
  if (!a) return;
  e.preventDefault();
  const h = a.getAttribute('href') ?? '';
  if ((plain || e.ctrlKey || e.metaKey) && !h.startsWith('#') && safeHref(h)) host.openExternal(h);
};

export default function DocEditor({ data, onChange, onApi }: EditorProps<DocData>) {
  const [page, setPage] = useState(data.page);
  const cur = useRef(data), box = useRef<HTMLDivElement>(null);
  const [zoom, setZoom] = useState(1), [finding, setFinding] = useState(false), [hf, setHf] = useState<HeadFoot>({ header: data.header, footer: data.footer });
  const push = (d: Partial<DocData>) => { cur.current = { ...cur.current, ...d }; onChange(cur.current); };
  const ed = useEditor({
    extensions, content: data.body as any, autofocus: 'start', shouldRerenderOnTransaction: false,
    onUpdate: ({ editor }) => push({ body: editor.getJSON() as any }),
    editorProps: {
      handleDoubleClickOn: (_v, _p, node, pos) => { if (node.type.name !== 'footnote') return false; void editNote(ed, pos); return true; },
      attributes: { 'aria-label': 'Document text', spellcheck: 'true' },
      handlePaste: (view, e) => {
        const f = [...(e.clipboardData?.files ?? [])].find((x) => x.type.startsWith('image/'));
        if (!f || e.clipboardData?.types.includes('text/html')) return false;
        readImage(f).then((im) => { if (!im) return; const k = Math.min(1, inner(cur.current.page) / im.width); view.dispatch(view.state.tr.replaceSelectionWith(view.state.schema.nodes.image.create({ src: im.src, width: Math.round(im.width * k), height: Math.round(im.height * k) }))); });
        return true;
      },
    },
  });
  const h = useEditorState({ editor: ed, selector: ({ editor: e }) => ({ u: e.can().undo(), r: e.can().redo() }) });
  useEffect(() => { onApi({ undo: () => ed.chain().focus().undo().run(), redo: () => ed.chain().focus().redo().run(), canUndo: h.u, canRedo: h.r }); }, [ed, h.u, h.r, onApi]);
  const notes = useEditorState({ editor: ed, selector: ({ editor: e }) => { const l: { pos: number; text: string }[] = []; e.state.doc.descendants((n, pos) => { if (n.type.name === 'footnote') l.push({ pos, text: n.attrs.text }); }); return l; } });
  const hits = useEditorState({ editor: ed, selector: ({ editor: e }) => { const s = found(e); return { count: s.hits.length, at: s.at }; } });
  useEffect(() => { const p = findPlugin(); ed.registerPlugin(p); return () => { if (!ed.isDestroyed) ed.unregisterPlugin((p as any).key); }; }, [ed]);
  useEffect(() => { const f = (e: KeyboardEvent) => { if ((e.ctrlKey || e.metaKey) && !e.altKey && /^[fh]$/i.test(e.key)) { e.preventDefault(); setFinding(true); } }; addEventListener('keydown', f); return () => removeEventListener('keydown', f); }, []);
  const headFoot = async () => { const v = await askHeadFoot(hf, !!cur.current.richHf); if (v) { setHf(v); push(v); } };
  const strip = (s: Strip | undefined, where: string) => s && <button type="button" className={`hf ${where}`} style={{ left: page.left + 'pt', right: page.right + 'pt', height: (where === 'at-top' ? page.top : page.bottom) + 'pt' }} title="Change the header and footer" onClick={headFoot}>{s.map((x, i) => <span key={i}>{x.replace(/\{pages?\}/g, '#')}</span>)}</button>;
  const count = () => { const { from, to, empty } = ed.state.selection, t = (a: number, b: number) => ed.state.doc.textBetween(a, b, '\n', ' '), n = (s: string) => (s.match(/[\p{L}\p{N}][\p{L}\p{N}'’.-]*/gu) ?? []).length, all = t(0, ed.state.doc.content.size); return `${n(all).toLocaleString()} words, ${all.replace(/\n/g, '').length.toLocaleString()} characters${empty ? '' : ` (${n(t(from, to)).toLocaleString()} words selected)`}`; };
  // On narrow screens text reflows to the screen instead of shrinking the page.
  const [narrow, setNarrow] = useState(false);
  useEffect(() => {
    const o = new ResizeObserver(([e]) => { const w = e.contentRect.width; setNarrow(w < 640); setZoom(w < 640 ? 1 : Math.min(1, (w - 32) / (page.width / 0.75))); });
    o.observe(box.current!);
    return () => o.disconnect();
  }, [page.width]);
  const set = (p: Partial<PageSetup>) => { const n = { ...page, ...p }; setPage(n); push({ page: n }); };
  const D = data.defaults, land = page.width > page.height;
  const vars = { '--font': fontStack(D.font), '--size': D.size + 'pt', '--after': D.after + 'pt', '--line': D.line, '--ink': D.color } as React.CSSProperties;
  return (
    <>
      <nav className="tools" aria-label="Formatting">
        <TextTools ed={ed} base={D} doc={{ maxWidth: inner(page), headFoot }} />
        <Pop icon={FileCog} label="Page setup">
          {() => (
            <>
              <h3>Paper</h3>
              {SIZES.map(([n, w, ht]) => <Item key={n} on={Math.abs(Math.min(page.width, page.height) - w) < 3 && Math.abs(Math.max(page.width, page.height) - ht) < 3} onClick={() => set(land ? { width: ht, height: w } : { width: w, height: ht })}>{n}</Item>)}
              <h3>Direction</h3>
              <Item on={!land} onClick={() => land && set({ width: page.height, height: page.width })}>Portrait</Item>
              <Item on={land} onClick={() => !land && set({ width: page.height, height: page.width })}>Landscape</Item>
              <h3>Margins</h3>
              {MARGINS.map(([n, m]) => <Item key={n} on={page.left === m && page.right === m} onClick={() => set({ left: m, right: m, top: m, bottom: m })}>{n}</Item>)}
            </>
          )}
        </Pop>
        <Sep />
        <Pop icon={ListTree} label="Outline and word count">
          {(close) => { const l = headings(ed.getJSON() as any, 6); return (
            <div className="outline">
              <h3>{count()}</h3>
              {l.length ? l.map((x) => <Item key={x.i} style={{ paddingLeft: 10 + (x.level - 1) * 14 }} onClick={() => { close(); goHeading(ed, x.i); }}>{x.text}</Item>) : <p>Give a line a Heading style and it will be listed here to jump to.</p>}
            </div>
          ); }}
        </Pop>
        <Btn icon={Search} label="Find and replace" on={finding} onClick={() => setFinding(!finding)} />
      </nav>
      {finding && <FindBar onClose={() => { setFinding(false); ed.commands.focus(); }} f={{ ...hits, find: (t, exact) => { if (!ed.isDestroyed) setFind(ed, t ? matcher(t, exact) : null); }, step: (d) => stepFind(ed, d), replace: (by) => replaceFind(ed, by, false), replaceAll: (by) => { const n = replaceFind(ed, by, true); void tell(`${n} ${n === 1 ? 'place' : 'places'} changed`); } }} />}
      <div className="desk" ref={box} onClick={(e) => { const t = e.target as HTMLElement; if (t.closest('.desk') && !t.closest('.ProseMirror, .fn-list, .hf')) ed.commands.focus('end'); }}>
        <div className={`page rich ${narrow ? 'narrow' : ''}`} style={{ ...vars, ...(narrow ? {} : { width: page.width + 'pt', minHeight: page.height + 'pt', padding: `${page.top}pt ${page.right}pt ${page.bottom}pt ${page.left}pt`, zoom }) }} onClick={(e) => linkClick(e)}>
          {!narrow && strip(hf.header, 'at-top')}
          <EditorContent editor={ed} />
          {notes.length > 0 && <div className="fn-list">{notes.map((n, i) => <button key={i} type="button" title="Edit footnote" onClick={() => editNote(ed, n.pos)}><sup>{i + 1}</sup> {n.text}</button>)}</div>}
          {!narrow && strip(hf.footer, 'at-end')}
        </div>
      </div>
    </>
  );
}
const inner = (p: PageSetup) => Math.round((p.width - p.left - p.right) / 0.75);
