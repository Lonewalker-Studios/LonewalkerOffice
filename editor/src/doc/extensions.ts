import { Extension, Node as TNode } from '@tiptap/core';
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
  ParaFormat, raw('rawInline', true), raw('rawBlock', false), PageBreak, ChartNode,
];
