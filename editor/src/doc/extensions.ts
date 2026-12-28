import { Extension, Node as TNode, type Editor } from '@tiptap/core';
import Highlight from '@tiptap/extension-highlight';
import Image from '@tiptap/extension-image';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import { Table, TableCell, TableHeader, TableRow } from '@tiptap/extension-table';
import TextAlign from '@tiptap/extension-text-align';
import { Color, FontFamily, FontSize, TextStyle } from '@tiptap/extension-text-style';
import StarterKit from '@tiptap/starter-kit';
import { editChart } from '../chart/ChartDialog';
import { cleanChart } from '../chart/model';
import { chartSvg } from '../chart/svg';
import { headings, tocHtml } from '../formats/docparts';
import { fontStack, safeHref } from '../formats/rich';

/** Attributes carried for the file formats but never shown. */
const hidden = (keepOnSplit = true) => ({ default: null, rendered: false, keepOnSplit });
const css = (name: string, prop: string, unit: string) => ({
  default: null,
  renderHTML: (a: Record<string, any>) => (a[name] == null ? {} : { style: `${prop}: ${+a[name]}${unit}` }),
});
const ParaFormat = Extension.create({
  name: 'paraFormat',
  addGlobalAttributes() {
    return [
      {
        types: ['paragraph', 'heading'],
        attributes: {
          indent: css('indent', 'margin-left', 'pt'), first: css('first', 'text-indent', 'pt'),
          before: css('before', 'margin-top', 'pt'), after: css('after', 'margin-bottom', 'pt'), line: { default: null, renderHTML: (a: any) => (a.line == null ? {} : { style: `line-height: calc(${+a.line} * var(--lh, 1.2))` }) },
          // Size of the cursor in an empty slide paragraph.
          fontSize: css('fontSize', 'font-size', 'pt'),
          pStyle: hidden(), numPr: hidden(), pBdr: hidden(), sectPr: hidden(false), breakBefore: hidden(false),
        },
      },
      { types: ['table', 'tableRow'], attributes: { props: hidden() } },
    ];
  },
  addKeyboardShortcuts() {
    return { 'Mod-Enter': () => this.editor.chain().focus().insertContent([{ type: 'pageBreak' }]).run() };
  },
});
const raw = (name: string, inline: boolean) =>
  TNode.create({
    name, inline, group: inline ? 'inline' : 'block', atom: true, selectable: true,
    addAttributes: () => ({ xml: { default: '', rendered: false }, label: { default: '', rendered: false } }),
    renderHTML: ({ node }) => [inline ? 'span' : 'div', { class: node.attrs.label ? 'raw' : 'raw raw-empty', title: 'Kept as it is in the original file' }, node.attrs.label || ''],
  });
const ChartNode = TNode.create({
  name: 'chart', inline: true, group: 'inline', atom: true, selectable: true, draggable: true,
  addAttributes: () => ({ chart: { default: null, rendered: false }, width: { default: 480, rendered: false }, height: { default: 288, rendered: false }, raw: { default: null, rendered: false }, was: { default: null, rendered: false } }),
  parseHTML: () => [{ tag: 'span[data-chart]', getAttrs: (e) => { try { const { width, height, chart } = JSON.parse((e as HTMLElement).dataset.chart!), c = cleanChart(chart); return c ? { chart: c, width: +width || 480, height: +height || 288 } : false; } catch { return false; } } }],
  renderHTML: ({ node: { attrs: a } }) => ['span', { class: 'chart', 'data-chart': JSON.stringify({ chart: a.chart, width: a.width, height: a.height }) }],
  addNodeView: () => ({ node, editor, getPos }) => {
    const dom = document.createElement('span');
    dom.className = 'chart';
    const draw = (a: Record<string, any>) => { dom.innerHTML = a.chart ? chartSvg(a.chart, a.width, a.height) : ''; };
    draw(node.attrs);
    let now = node;
    dom.ondblclick = () => editChart(now.attrs.chart).then((chart) => { const at = getPos(); if (chart && at != null) editor.view.dispatch(editor.state.tr.setNodeMarkup(at, undefined, { ...now.attrs, chart })); });
    return { dom, update: (n) => { if (n.type !== now.type) return false; if (n.attrs !== now.attrs) draw(n.attrs); now = n; return true; } };
  },
});
const PageBreak = TNode.create({
  name: 'pageBreak', inline: true, group: 'inline', atom: true,
  parseHTML: () => [{ tag: 'span.page-break' }],
  renderHTML: () => ['span', { class: 'page-break' }],
});
const Footnote = TNode.create({
  name: 'footnote', inline: true, group: 'inline', atom: true, selectable: true,
  addAttributes: () => ({ text: { default: '', parseHTML: (e: HTMLElement) => e.dataset.text ?? '', renderHTML: (a: any) => ({ 'data-text': a.text, title: a.text }) }, was: { default: null, rendered: false }, xml: { default: null, rendered: false } }),
  parseHTML: () => [{ tag: 'sup.fn' }],
  renderHTML: ({ HTMLAttributes }) => ['sup', { ...HTMLAttributes, class: 'fn' }],
});
/** The number of the slide it is on; `SlideView` sets the counter. */
const SlideNum = TNode.create({ name: 'slideNum', inline: true, group: 'inline', atom: true, parseHTML: () => [{ tag: 'span.slide-num' }], renderHTML: () => ['span', { class: 'slide-num' }] });
/** A list of the headings that keeps itself up to date. */
const Toc = TNode.create({
  name: 'toc', group: 'block', atom: true, selectable: true,
  addAttributes: () => ({ title: { default: '', parseHTML: (e: HTMLElement) => e.title, renderHTML: (a: any) => ({ title: a.title }) }, was: { default: null, rendered: false }, xml: { default: null, rendered: false } }),
  parseHTML: () => [{ tag: 'div.toc' }],
  renderHTML: ({ HTMLAttributes }) => ['div', { ...HTMLAttributes, class: 'toc' }],
  addNodeView: () => ({ editor, node }) => {
    const dom = document.createElement('div');
    dom.className = 'toc';
    let last = '';
    const draw = () => { const h = tocHtml(headings(editor.getJSON() as any), node.attrs.title); if (h !== last) dom.innerHTML = last = h; };
    dom.onclick = (e) => { const i = /#h-(\d+)$/.exec((e.target as HTMLElement).closest('a')?.getAttribute('href') ?? '')?.[1]; if (i) goHeading(editor, +i); };
    draw(); editor.on('update', draw);
    return { dom, ignoreMutation: () => true, destroy: () => { editor.off('update', draw); } };
  },
});
/** Put the cursor in a heading, counted from the top. */
export function goHeading(ed: Editor, i: number) {
  let at = -1;
  ed.state.doc.descendants((n, pos) => { if (n.type.name === 'heading' && i-- === 0) at = pos; return at < 0; });
  if (at < 0) return;
  ed.chain().focus(at + 1, { scrollIntoView: false }).run();
  (ed.view.nodeDOM(at) as HTMLElement | null)?.scrollIntoView({ block: 'start', behavior: 'smooth' });
}
const cellAttrs = {
  background: { default: null, parseHTML: (e: HTMLElement) => e.style.backgroundColor || null, renderHTML: (a: any) => (a.background ? { style: `background-color: ${a.background}` } : {}) },
  props: hidden(),
};

export const extensions = [
  StarterKit.configure({ link: { openOnClick: false, autolink: true, isAllowedUri: (u) => !!safeHref(u) }, heading: { levels: [1, 2, 3, 4, 5, 6] }, trailingNode: false }),
  TextStyle, Color,
  FontFamily.extend({
    addGlobalAttributes() {
      return [{ types: ['textStyle'], attributes: { fontFamily: { default: null, parseHTML: (e: HTMLElement) => e.style.fontFamily.split(',')[0].replace(/["']/g, '') || null, renderHTML: (a: any) => (a.fontFamily ? { style: `font-family: ${fontStack(a.fontFamily)}` } : {}) } } }];
    },
  }),
  FontSize, Subscript, Superscript,
  Highlight.configure({ multicolor: true }),
  TextAlign.configure({ types: ['heading', 'paragraph'] }),
  Image.extend({
    addAttributes() { return { ...this.parent?.(), raw: { default: null, rendered: false } }; },
  }).configure({ inline: true, allowBase64: true }),
  Table.configure({ resizable: true, cellMinWidth: 24 }),
  TableRow, TableHeader.extend({ addAttributes() { return { ...this.parent?.(), ...cellAttrs }; } }), TableCell.extend({ addAttributes() { return { ...this.parent?.(), ...cellAttrs }; } }),
  ParaFormat, raw('rawInline', true), raw('rawBlock', false), PageBreak, ChartNode, Footnote, Toc, SlideNum,
];
