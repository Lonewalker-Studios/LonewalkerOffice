import type { Editor } from '@tiptap/react';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import type { Node as PMNode } from '@tiptap/pm/model';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

interface State { re: RegExp | null; hits: { from: number; to: number }[]; at: number }
const key = new PluginKey<State>('find');
const look = (doc: PMNode, re: RegExp | null) => {
  const hits: State['hits'] = [];
  if (re) doc.descendants((n, pos) => {
    if (!n.isTextblock) return true;
    // One character per position, so an index in the text is a place in the document.
    const t = n.textBetween(0, n.content.size, undefined, '\ufffc');
    re.lastIndex = 0;
    for (let m = re.exec(t); m && m[0]; m = re.exec(t)) hits.push({ from: pos + 1 + m.index, to: pos + 1 + m.index + m[0].length });
    return false;
  });
  return hits;
};
export const findPlugin = () => new Plugin<State>({
  key,
  state: {
    init: () => ({ re: null, hits: [], at: -1 }),
    apply: (tr, s) => {
      const m = tr.getMeta(key) as Partial<State> | undefined;
      if (!m && (!tr.docChanged || !s.re)) return s;
      const re = m && 're' in m ? m.re ?? null : s.re, hits = tr.docChanged || (m && 're' in m) ? look(tr.doc, re) : s.hits;
      return { re, hits, at: hits.length ? Math.max(0, Math.min(m?.at ?? s.at, hits.length - 1)) : -1 };
    },
  },
  props: { decorations: (st) => { const s = key.getState(st)!; return s.hits.length ? DecorationSet.create(st.doc, s.hits.slice(0, 5000).map((h, i) => Decoration.inline(h.from, h.to, { class: i === s.at ? 'found now' : 'found' }))) : null; } },
});
export const found = (ed: Editor) => key.getState(ed.state) ?? { re: null, hits: [], at: -1 };
const show = (ed: Editor) => requestAnimationFrame(() => ed.view.dom.querySelector('.found.now')?.scrollIntoView({ block: 'center' }));
export function setFind(ed: Editor, re: RegExp | null) {
  const from = ed.state.selection.from, i = look(ed.state.doc, re).findIndex((h) => h.from >= from);
  ed.view.dispatch(ed.state.tr.setMeta(key, { re, at: Math.max(0, i) }));
  if (re) show(ed);
}
export function stepFind(ed: Editor, d: 1 | -1) { const s = found(ed), n = s.hits.length; if (n) { ed.view.dispatch(ed.state.tr.setMeta(key, { at: (s.at + d + n) % n })); show(ed); } }
export function replaceFind(ed: Editor, by: string, all: boolean): number {
  const s = found(ed), list = all ? [...s.hits].reverse() : s.hits.slice(s.at, s.at + 1), tr = ed.state.tr;
  for (const h of list) if (by) tr.insertText(by, h.from, h.to); else tr.delete(h.from, h.to);
  if (list.length) {
    // Carry on after the new text, so replacing "a" with "aa" moves along.
    const next = all ? 0 : look(tr.doc, s.re).findIndex((h) => h.from >= list[0].from + by.length);
    ed.view.dispatch(tr.setMeta(key, { at: Math.max(0, next) }));
    show(ed);
  }
  return list.length;
}
