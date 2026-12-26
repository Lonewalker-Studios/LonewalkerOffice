import { EditorContent, useEditor, useEditorState } from '@tiptap/react';
import { FileCog } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import type { EditorProps } from '../app/App';
import { host } from '../app/host';
import { Item, Pop } from '../app/ui';
import { fontStack, safeHref } from '../formats/rich';
import type { DocData, PageSetup } from '../types';
import { extensions } from './extensions';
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
  const [zoom, setZoom] = useState(1);
  const push = (d: Partial<DocData>) => { cur.current = { ...cur.current, ...d }; onChange(cur.current); };
  const ed = useEditor({
    extensions, content: data.body as any, autofocus: 'start', shouldRerenderOnTransaction: false,
    onUpdate: ({ editor }) => push({ body: editor.getJSON() as any }),
    editorProps: {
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
        <TextTools ed={ed} base={D} doc={{ maxWidth: inner(page) }} />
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
      </nav>
      <div className="desk" ref={box} onClick={(e) => { const t = e.target as HTMLElement; if (t.closest('.desk') && !t.closest('.ProseMirror')) ed.commands.focus('end'); }}>
        <div className={`page rich ${narrow ? 'narrow' : ''}`} style={{ ...vars, ...(narrow ? {} : { width: page.width + 'pt', minHeight: page.height + 'pt', padding: `${page.top}pt ${page.right}pt ${page.bottom}pt ${page.left}pt`, zoom }) }} onClick={(e) => linkClick(e)}>
          <EditorContent editor={ed} />
        </div>
      </div>
    </>
  );
}
const inner = (p: PageSetup) => Math.round((p.width - p.left - p.right) / 0.75);
