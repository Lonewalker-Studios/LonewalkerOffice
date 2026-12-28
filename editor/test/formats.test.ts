import { mkdirSync, readFileSync, writeFileSync } from 'fs';
import JSZip from 'jszip';
import { describe, expect, test } from 'vitest';
import { openFile, SAVE, saveFile } from '../src/formats';
import { plainText, toHtml } from '../src/formats/rich';
import { Calc, FErr } from '../src/sheet/formula';
import { newBook, newDoc, newSlide, newSlides, type Node, type Project, type SheetData, type SlidesData } from '../src/types';

const fx = (f: string) => new Uint8Array(readFileSync('test/fixtures/' + f));
// Set OUT to also keep the written files, for checking them in Office.
const OUT = process.env.OUT;
if (OUT) mkdirSync(OUT, { recursive: true });
async function trip(p: Project, ext: string, tag: string) {
  const b = await saveFile(p, ext);
  if (OUT) writeFileSync(`${OUT}/${tag}.${ext}`, b);
  return openFile(`x.${ext}`, b);
}
const text = (p: Project): string => {
  const d = p.data;
  if (d.kind === 'doc') return plainText(d.body);
  if (d.kind === 'slides') return d.slides.map((s) => s.els.map((e) => plainText(e.doc)).join('|')).join('\n---\n');
  const c = new Calc(d);
  return d.sheets.map((s, i) => Object.keys(s.rows).flatMap((r) => Object.keys(s.rows[+r]).map((k) => { const v = c.get(i, +r, +k); return v == null ? '' : `${r},${k}=${v instanceof FErr ? v.code : v}`; })).filter(Boolean).join(' ')).join('\n');
};
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAYAAACNMs+9AAAAFUlEQVR42mNkYPhfz0AEYBxVSF+FABJADveWkH6oAAAAAElFTkSuQmCC';
const t = (s: string, ...marks: any[]): Node => ({ type: 'text', text: s, marks });

describe('Word processing', () => {
  for (const f of ['w.docx', 'w.doc', 'w.odt', 'w.rtf']) test(`opens ${f} made by Word`, async () => {
    const p = await openFile(f, fx(f)), h = toHtml((p.data as any).body), s = text(p);
    expect(s).toContain('Plain then bold and red italic café 你好');
    expect(h).toMatch(/<h1[^>]*>.*Quarterly Report/);
    expect(h).toMatch(/<strong>bold<\/strong>/);
    expect(h).toMatch(/color:#ff0000[^>]*"><em>red italic/);
    expect(h).toMatch(/text-align:center[^>]*><span style="font-size:20pt/);
    expect(h).toMatch(/<ul>.*First bullet.*Second bullet.*<\/ul><ol start="1">.*Step one.*Step two/s);
    expect(h).toContain('href="https://example.com/"');
    expect(h).toMatch(/<table>.*A1 cell.*B1 cell.*A2 cell.*B2 cell.*<\/table>/s);
    for (const { ext } of SAVE.doc) {
      const q = await trip(p, ext, 'from-' + f.replace('.', ''));
      if (['txt', 'md', 'html'].includes(ext)) { expect(text(q)).toContain('Second bullet'); continue; }
      const strip = (x: string) => x.replace(/[†\s]+/g, ' ').trim();
      expect(strip(text(q)), ext).toBe(strip(s));
      expect(toHtml((q.data as any).body)).toMatch(/<ul>.*First bullet.*<\/ul><ol start="1">.*Step two/s);
    }
  });

  test('editing a .docx keeps headers, footnotes and comments', async () => {
    const p = await openFile('w.docx', fx('w.docx'));
    const d = p.data as any;
    d.body.content[0].content[0].text = 'Annual Report';
    const b = await saveFile(p, 'docx');
    if (OUT) writeFileSync(`${OUT}/edited.docx`, b);
    const z = await JSZip.loadAsync(b), before = await JSZip.loadAsync(fx('w.docx'));
    const x = await z.file('word/document.xml')!.async('string');
    expect(x).toContain('Annual Report');
    expect(x).toMatch(/footnoteReference/); expect(x).toMatch(/commentReference/); expect(x).toMatch(/headerReference/);
    for (const n of Object.keys(before.files)) if (!/document\.xml|Content_Types/.test(n)) expect(z.file(n), n).toBeTruthy();
  });

  test('a document made here survives every rich format', async () => {
    const d = newDoc();
    const li = (s: string, ...more: Node[]): Node => ({ type: 'listItem', content: [{ type: 'paragraph', content: [t(s)] }, ...more] });
    d.body.content = [
      { type: 'heading', attrs: { level: 2, textAlign: 'center' }, content: [t('Títle & <tags>')] },
      { type: 'paragraph', attrs: { indent: 36, line: 1.5 }, content: [t('big', { type: 'textStyle', attrs: { fontSize: '24pt', color: '#cc0000', fontFamily: 'Georgia' } }), t(' x'), t('2', { type: 'superscript' }), t(' marked', { type: 'highlight', attrs: { color: '#ffff00' } }), t(' 😀 {b\\r}')] },
      { type: 'bulletList', content: [li('one', { type: 'orderedList', attrs: { start: 1, type: 'a' }, content: [li('one a'), li('one b')] }), li('two')] },
      { type: 'orderedList', attrs: { start: 3 }, content: [li('three'), li('four')] },
      { type: 'table', content: [{ type: 'tableRow', content: [{ type: 'tableCell', attrs: { colspan: 2, rowspan: 1, background: '#ffeeaa' }, content: [{ type: 'paragraph', content: [t('wide')] }] }] }, { type: 'tableRow', content: ['l', 'r'].map((s) => ({ type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: [{ type: 'paragraph', content: [t(s)] }] })) }] },
      { type: 'paragraph', content: [{ type: 'image', attrs: { src: PNG, width: 40, height: 30 } }, { type: 'pageBreak' }, t('next page')] },
    ];
    const p: Project = { name: 'n', data: d, lossy: [] };
    for (const ext of ['lop', 'docx', 'odt', 'fodt', 'rtf']) {
      const h = toHtml(((await trip(p, ext, 'made')).data as any).body);
      expect(h, ext).toMatch(/<h2[^>]*text-align:center[^>]*>Títle &amp; &lt;tags&gt;/);
      expect(h, ext).toMatch(/color:#cc0000;font-size:24pt;font-family:&quot;Georgia/);
      expect(h, ext).toContain('<sup>2</sup>'); expect(h, ext).toContain('😀 {b\\r}');
      expect(h, ext).toMatch(/background-color:#ffff00/);
      expect(h, ext).toMatch(/margin-left:36pt[^"]*line-height:calc\(1.5 /);
      expect(h, ext).toMatch(/<ul><li><p[^>]*>one<\/p><ol start="1" type="a"><li>.*one b.*<\/ol><\/li><li>.*two.*<\/ul><ol start="3">/s);
      expect(h, ext).toContain('width="40" height="30"');
      if (ext !== 'rtf') expect(h, ext).toContain('colspan="2"');
      expect(h, ext).toContain('next page');
    }
  });
});

describe('Spreadsheets', () => {
  const want = '0,0=Item 0,1=Price 0,2=Qty 0,3=Total 0,5=Merged 1,0=Item 2 1,1=3 1,2=2 1,3=6';
  for (const f of ['x.xlsx', 'x.xls', 'x.xlsb', 'x.ods']) test(`opens ${f} made by Excel`, async () => {
    const p = await openFile(f, fx(f)), s = text(p), d = p.data as SheetData;
    expect(s.startsWith(want)).toBe(true);
    expect(s).toContain('7,0=135'); expect(s).toContain('9,0=13.5'); expect(s).toContain('10,0=none'); expect(s).toMatch(/\n0,0=270$/);
    if (f !== 'x.xlsb') expect(d.styles[d.sheets[0].rows[0][0].s!]).toMatchObject({ b: true });
    expect(d.sheets[0].merges).toEqual([{ r1: 0, c1: 5, r2: 1, c2: 6 }]);
    for (const { ext } of SAVE.sheet) {
      const q = await trip(p, ext, 'from-' + f.replace('.', ''));
      if (ext === 'csv') expect(text(q)).toContain('1,1=$3.00'); else expect(text(q), ext).toBe(s);
    }
  });
  test('editing an .xlsx keeps its chart and comment', async () => {
    const p = await openFile('x.xlsx', fx('x.xlsx')), d = p.data as SheetData;
    d.sheets[0].rows[1][1] = { ...d.sheets[0].rows[1][1], v: 100 };
    d.styles.push({ ...d.styles[1], bg: '#00ff00' }); d.sheets[0].rows[0][0] = { ...d.sheets[0].rows[0][0], ss: undefined, v: 'Changed', s: d.styles.length - 1 };
    const b = await saveFile(p, 'xlsx');
    if (OUT) writeFileSync(`${OUT}/edited.xlsx`, b);
    const z = await JSZip.loadAsync(b);
    expect(z.file(/xl\/charts\/chart/).length).toBeGreaterThan(0);
    expect(z.file(/comments/).length).toBeGreaterThan(0);
    const q = (await openFile('a.xlsx', b)).data as SheetData;
    expect(new Calc(q).get(0, 7, 0)).toBe(329);
    expect(q.styles[q.sheets[0].rows[0][0].s!]).toMatchObject({ b: true, bg: '#00ff00' });
  });
  test('styles, dates and formulas made here survive', async () => {
    const d = newBook();
    d.styles.push({ b: true, bg: '#ffeeaa', color: '#cc0000', align: 'center', border: { b: { w: 'thin', c: '#000000' } } }, { nf: 'yyyy-mm-dd' }, { nf: '0.0%' });
    d.sheets[0].rows = { 0: { 0: { v: ' <A & "b"> ', s: 1 }, 1: { v: 45000, s: 2 }, 2: { v: 0.125, s: 3 }, 3: { v: true } }, 4: { 1: { f: 'SUM(C1:C1)*8' }, 2: { f: '1/0' }, 3: { v: '007' } } };
    d.sheets[0].colW = { 1: 200 };
    for (const ext of ['lop', 'xlsx', 'ods', 'fods']) {
      const q = await trip({ name: 'n', data: d, lossy: [] }, ext, 'made'), e = q.data as SheetData;
      expect(text(q), ext).toBe(text({ name: '', data: d, lossy: [] }));
      expect(e.styles[e.sheets[0].rows[0][0].s!], ext).toMatchObject({ b: true, bg: '#ffeeaa', color: '#cc0000', align: 'center', border: { b: { w: 'thin' } } });
      expect(e.styles[e.sheets[0].rows[0][1].s!].nf, ext).toMatch(/yyyy.*mm.*dd/);
      expect(Math.abs(e.sheets[0].colW[1] - 200), ext).toBeLessThan(2);
    }
  });
});

describe('Presentations', () => {
  for (const f of ['p.pptx', 'p.ppt', 'p.odp']) test(`opens ${f} made by PowerPoint`, async () => {
    const p = await openFile(f, fx(f)), d = p.data as SlidesData, s = text(p);
    expect([d.w, d.h, d.slides.length]).toEqual([1280, 720, 3]);
    expect(s).toMatch(/^Deck title\n\|The subtitle/);
    expect(toHtml(d.slides[1].els[1].doc!)).toMatch(/<ul><li>.*Alpha.*<ul><li>.*Beta.*<\/ul><\/li><li>.*#ff0000.*<strong>Gamma/s);
    expect(d.slides[2].els.find((e) => plainText(e.doc).includes('Oval'))).toMatchObject({ shape: 'ellipse', fill: '#00aa00', x: 133.33, w: 266.67 });
    expect(s).toMatch(/T1[\s\S]*T4/);
    for (const { ext } of SAVE.slides) expect(text(await trip(p, ext, 'from-' + f.replace('.', ''))), ext).toBe(s);
  });
  test('editing a .pptx touches only what changed', async () => {
    const p = await openFile('p.pptx', fx('p.pptx')), d = p.data as SlidesData;
    const e = d.slides[1].els[0];
    e.doc = { type: 'doc', content: [{ type: 'paragraph', content: [t('New heading')] }] };
    d.slides[2].els[0] = { ...d.slides[2].els[0], x: 200, fill: '#0000ff' };
    d.slides.push({ ...d.slides[1], id: 'copy' }, newSlide('content'));
    d.slides.splice(0, 1);
    const b = await saveFile(p, 'pptx');
    if (OUT) writeFileSync(`${OUT}/edited.pptx`, b);
    const q = (await openFile('a.pptx', b)).data as SlidesData;
    expect(q.slides.map((s) => plainText(s.els[0]?.doc).trim())).toEqual(['New heading', 'Oval', 'New heading', '']);
    expect(q.slides[1].els[0]).toMatchObject({ x: 200, fill: '#0000ff', shape: 'ellipse' });
    // The copy has its own page of notes.
    expect((await JSZip.loadAsync(b)).file(/notesSlide\d+\.xml$/).length).toBe(2);
    expect(q.slides.map((s) => s.notes)).toEqual(['Speaker notes', undefined, 'Speaker notes', undefined]);
  });
  test('slides made here survive', async () => {
    const d = newSlides();
    d.slides[0].bg = '#102030';
    d.slides[0].els[0].doc = { type: 'doc', content: [{ type: 'paragraph', attrs: { textAlign: 'center' }, content: [t('Hello', { type: 'textStyle', attrs: { fontSize: '48pt', color: '#ffffff' } })] }] };
    d.slides[0].els.push({ id: 'i', type: 'image', x: 10, y: 20, w: 100, h: 50, rot: 30, src: PNG }, { id: 'l', type: 'shape', shape: 'line', x: 0, y: 0, w: 50, h: 50, stroke: '#ff0000', strokeW: 3 }, { id: 'a', type: 'shape', shape: 'rightArrow', x: 300, y: 300, w: 80, h: 40, fill: '#00ff00', doc: { type: 'doc', content: [{ type: 'paragraph' }] } });
    for (const ext of ['lop', 'pptx', 'odp', 'fodp']) {
      const q = (await trip({ name: 'n', data: d, lossy: [] }, ext, 'made')).data as SlidesData, s = q.slides[0];
      expect(s.bg, ext).toBe('#102030');
      expect(toHtml(s.els[0].doc!), ext).toMatch(/text-align:center.*color:#ffffff;font-size:48pt.*Hello/);
      const im = s.els.find((e) => e.type === 'image')!;
      expect(im.rot, ext).toBe(30); expect(Math.abs(im.x - 10) + Math.abs(im.y - 20), ext).toBeLessThan(0.5);
      expect(s.els.find((e) => e.shape === 'rightArrow'), ext).toMatchObject({ fill: '#00ff00' });
      expect(s.els.find((e) => e.shape === 'line'), ext).toMatchObject({ stroke: '#ff0000', strokeW: 3 });
    }
  });
});

test('wrong extensions and bad files', async () => {
  expect((await openFile('photo.bin', fx('w.docx'))).ext).toBe('docx');
  expect((await openFile('noext', fx('p.ppt'))).ext).toBe('ppt');
  await expect(openFile('a.docx', new Uint8Array([1, 2, 3]))).rejects.toThrow(/damaged/);
  await expect(openFile('a.exe', new Uint8Array([77, 90, 0]))).rejects.toThrow(/can't open .exe/);
  await expect(openFile('a.lop', new Uint8Array([1]))).rejects.toThrow(/damaged/);
});
