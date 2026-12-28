/** Rich text is Tiptap/ProseMirror JSON everywhere: documents, slide text, slide tables. */
export interface Mark { type: string; attrs?: Record<string, any> }
export interface Node {
  type: string;
  attrs?: Record<string, any>;
  content?: Node[];
  marks?: Mark[];
  text?: string;
}

export type Kind = 'doc' | 'sheet' | 'slides';

/** Sizes in points. */
export interface PageSetup { width: number; height: number; top: number; right: number; bottom: number; left: number }
export interface TextDefaults { font: string; size: number; after: number; line: number; color: string }

/** Left, middle and right. {page} and {pages} stand for the page number and the number of pages. */
export type Strip = [string, string, string];
export interface DocData { kind: 'doc'; body: Node; page: PageSetup; defaults: TextDefaults; header?: Strip; footer?: Strip; /** The original has more in its header or footer than text. */ richHf?: boolean }

export interface Border { w: string; c: string }
export interface CellStyle {
  b?: boolean; i?: boolean; u?: boolean; s?: boolean;
  color?: string; bg?: string; font?: string; size?: number;
  align?: 'left' | 'center' | 'right'; valign?: 'top' | 'middle' | 'bottom';
  wrap?: boolean; nf?: string;
  border?: { t?: Border; r?: Border; b?: Border; l?: Border };
  /** Index of the matching style in the file this was opened from. */
  xf?: number;
}
export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';
export interface ChartSeries {
  name: string; values: (number | null)[];
  /** Horizontal positions, for scatter charts. */
  xs?: (number | null)[];
  /** Drawn as a line over the columns. */
  line?: boolean;
  color?: string;
  /** Slice colours, for pies. */
  points?: (string | null)[];
  /** Where the data lives in the workbook; the numbers above are then the last known ones. */
  ref?: string; nameRef?: string; xRef?: string;
}
export interface Chart {
  type: ChartType; title: string; cats: string[]; catRef?: string; series: ChartSeries[];
  stacked?: 'stack' | 'percent';
  /** Horizontal bars listed from the bottom up. */
  up?: boolean;
  /** Text size in points. */
  size?: number;
  /** Number format of the values. */
  nf?: string;
}
/** A chart floating over the cells, in pixels from the top left cell. */
export interface SheetChart {
  id: string; x: number; y: number; w: number; h: number;
  /** Null for kinds we can only keep, not draw. */
  chart: Chart | null;
  /** Chart part in the original package, and the chart as it was read from there. */
  part?: string; was?: string;
}
export type Scalar = string | number | boolean | null;
export interface Cell {
  v?: Scalar;
  /** Formula without the leading "=". `v` then holds the last known result. */
  f?: string;
  /** Index into SheetData.styles. */
  s?: number;
  /** Shared-string index in the original file (keeps rich text of untouched cells). */
  ss?: number;
  /** Array-formula range. */
  arr?: string;
  /** A note attached to the cell. */
  n?: string;
}
/** Colour rules. `a` and `b` are formulas, seen from the top left cell of the rule, except for text and counts. */
export interface Cond { at: Merge[]; kind: 'cell' | 'formula' | 'text' | 'dup' | 'top' | 'bottom' | 'scale' | 'bar'; op?: string; a?: string; b?: string; style?: CellStyle; colors?: string[]; /** Rules after this one don't apply where it does. */ stop?: boolean }
/** What may be typed into cells. For a list, `a` is a quoted, comma-separated text or a range. */
export interface Valid { at: Merge[]; kind: 'list' | 'whole' | 'decimal' | 'date' | 'length'; op: string; a: string; b?: string; message?: string }
/** The first row holds the headings. `cols` lists the values still shown, by column. */
export interface SheetFilter extends Merge { cols: Record<number, string[]> }
export type Row = Record<number, Cell>;
export interface Merge { r1: number; c1: number; r2: number; c2: number }
export interface Sheet {
  id: string; name: string;
  rows: Record<number, Row>;
  colW: Record<number, number>; rowH: Record<number, number>;
  merges: Merge[];
  charts?: SheetChart[];
  /** How many rows and columns stay put while scrolling. */
  freeze?: { r: number; c: number };
  filter?: SheetFilter;
  conds?: Cond[];
  valids?: Valid[];
  /** The four above as they were in the original file, so untouched ones are left alone. */
  was?: { freeze: string; filter: string; conds: string; valids: string; notes: string };
  hidden?: boolean;
  /** Part path in the original package. */
  part?: string;
}
export interface SheetData { kind: 'sheet'; sheets: Sheet[]; styles: CellStyle[]; names?: Record<string, string> }

export type ShapeKind = 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'diamond' | 'rightArrow' | 'line' | 'path';
/** Slide geometry is in CSS pixels (96 dpi). */
export interface SlideEl {
  id: string;
  type: 'shape' | 'image' | 'table' | 'chart' | 'raw';
  x: number; y: number; w: number; h: number; rot?: number;
  flipH?: boolean; flipV?: boolean;
  shape?: ShapeKind;
  /** SVG path in a 0..100 box, for shape === 'path'. */
  path?: string;
  fill?: string; stroke?: string; strokeW?: number;
  doc?: Node;
  anchor?: 'top' | 'middle' | 'bottom';
  inset?: [number, number, number, number];
  src?: string;
  chart?: Chart;
  label?: string;
  /** Original XML and the slide part it belongs to. */
  raw?: string; part?: string;
}
export type Transition = 'fade' | 'push' | 'wipe' | 'cover';
export interface Slide { id: string; bg: string; decor?: SlideEl[]; els: SlideEl[]; part?: string; /** What the speaker wants to say. */ notes?: string; transition?: Transition }
export interface SlidesData { kind: 'slides'; w: number; h: number; slides: Slide[] }

export type Data = DocData | SheetData | SlidesData;

export interface Project {
  name: string;
  data: Data;
  /** The file as opened. Saving back patches this, so parts we don't model survive. */
  origin?: { ext: string; bytes: Uint8Array };
  /** The password the file was opened with; saving puts it back on. */
  password?: string;
  /** What would be lost if this were saved over the original. */
  lossy: string[];
}

export const DOC_DEFAULTS: TextDefaults = { font: 'Calibri', size: 11, after: 8, line: 1.15, color: '#000000' };
export const SLIDE_DEFAULTS: TextDefaults = { font: 'Calibri', size: 18, after: 0, line: 1, color: '#000000' };
export const HEADINGS: Record<number, { size: number; before: number; after: number; color: string }> = {
  1: { size: 20, before: 18, after: 6, color: '#1f3a5f' },
  2: { size: 16, before: 14, after: 4, color: '#1f3a5f' },
  3: { size: 13, before: 12, after: 4, color: '#1f3a5f' },
  4: { size: 12, before: 10, after: 2, color: '#1f3a5f' },
  5: { size: 11, before: 8, after: 2, color: '#1f3a5f' },
  6: { size: 11, before: 8, after: 2, color: '#595959' },
};
export const A4: PageSetup = { width: 595.3, height: 841.9, top: 72, right: 72, bottom: 72, left: 72 };

let n = 0;
export const uid = () => Date.now().toString(36) + (n++).toString(36) + Math.random().toString(36).slice(2, 6);

export const p = (text = ''): Node => (text ? { type: 'paragraph', content: [{ type: 'text', text }] } : { type: 'paragraph' });
export const docOf = (...content: Node[]): Node => ({ type: 'doc', content: content.length ? content : [p()] });

export function newDoc(): DocData {
  return { kind: 'doc', body: docOf(), page: { ...A4 }, defaults: { ...DOC_DEFAULTS } };
}
export function newSheet(name = 'Sheet1'): Sheet {
  return { id: uid(), name, rows: {}, colW: {}, rowH: {}, merges: [] };
}
export function newBook(): SheetData {
  return { kind: 'sheet', sheets: [newSheet()], styles: [{}] };
}
export function textEl(x: number, y: number, w: number, h: number, size: number, extra: Partial<SlideEl> = {}, align?: string): SlideEl {
  return {
    id: uid(), type: 'shape', shape: 'rect', x, y, w, h, anchor: 'top', inset: [10, 5, 10, 5],
    doc: docOf({ type: 'paragraph', attrs: { textAlign: align ?? null, fontSize: size } }), ...extra,
  };
}
export function newSlide(layout: 'title' | 'content' | 'blank' = 'content'): Slide {
  const els =
    layout === 'title'
      ? [
          textEl(120, 210, 1040, 130, 48, { anchor: 'bottom', label: 'Title' }, 'center'),
          textEl(200, 360, 880, 90, 24, { label: 'Subtitle' }, 'center'),
        ]
      : layout === 'content'
        ? [textEl(80, 45, 1120, 90, 36, { anchor: 'middle', label: 'Title' }), textEl(80, 160, 1120, 480, 22, { label: 'Text' })]
        : [];
  return { id: uid(), bg: '#ffffff', els };
}
export function newSlides(): SlidesData {
  return { kind: 'slides', w: 1280, h: 720, slides: [newSlide('title')] };
}
