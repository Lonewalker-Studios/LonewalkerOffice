import { mkdirSync, readFileSync, writeFileSync } from 'fs';
import { expect, test } from 'vitest';
import { openFile, saveFile } from '../src/formats';
import { docHtml, headings, marginCss, notes } from '../src/formats/docparts';
import { newDoc, type DocData, type Node } from '../src/types';

const OUT = process.env.OUT;
if (OUT) mkdirSync(OUT, { recursive: true });
const t = (text: string): Node => ({ type: 'text', text }), h = (level: number, s: string): Node => ({ type: 'heading', attrs: { level }, content: [t(s)] });
const doc = (): DocData => ({
  ...newDoc(), header: ['Acme & Co', '', 'Draft'], footer: ['', 'Page {page} of {pages}', ''],
  body: { type: 'doc', content: [
    { type: 'toc', attrs: { title: 'Contents' } }, h(1, 'First part'),
    { type: 'paragraph', content: [t('Some words'), { type: 'footnote', attrs: { text: 'The first <note>' } }, t(' and more'), { type: 'footnote', attrs: { text: 'Second' } }, t('.')] },
    h(2, 'A detail'), { type: 'paragraph', content: [t('Text')] }, h(1, 'Second part'), { type: 'paragraph', content: [t('End')] },
  ] },
});
for (const ext of ['docx', 'odt', 'fodt', 'lop']) test(`headers, notes and contents survive .${ext}`, async () => {
  const b = await saveFile({ name: 'x', data: doc(), lossy: [] }, ext);
  if (OUT) writeFileSync(`${OUT}/parts.${ext}`, b);
  const p = await openFile('x.' + ext, b), d = p.data as DocData;
  expect(d.header).toEqual(['Acme & Co', '', 'Draft']); expect(d.footer).toEqual(['', 'Page {page} of {pages}', '']);
  expect(notes(d.body)).toEqual(['The first <note>', 'Second']);
  expect(d.body.content![0]).toMatchObject({ type: 'toc', attrs: { title: 'Contents' } });
  expect(headings(d.body).map((x) => [x.level, x.text])).toEqual([[1, 'First part'], [2, 'A detail'], [1, 'Second part']]);
  expect([d.page.top, d.page.bottom, d.page.left]).toEqual([72, 72, 72].map((v) => expect.closeTo(v, 0)));
  expect(p.lossy).toEqual([]);
  // Change all of it and go round again.
  const footer: DocData['footer'] = ['', '', '{page}'];
  d.footer = footer; d.header = undefined;
  d.body.content![2].content![1].attrs!.text = 'Changed'; d.body.content![3].content![0].text = 'New name';
  const q = (await openFile('x.' + ext, await saveFile(p, ext))).data as DocData;
  if (OUT) writeFileSync(`${OUT}/parts2.${ext}`, await saveFile(p, ext));
  expect([q.header, q.footer]).toEqual([undefined, footer]); expect(notes(q.body)).toEqual(['Changed', 'Second']);
});
test('a Word file keeps its own header and note until they are changed', async () => {
  const p = await openFile('w.docx', new Uint8Array(readFileSync('test/fixtures/w.docx'))), d = p.data as DocData;
  expect(d.header?.join('')).toMatch(/\w/); expect(notes(d.body)[0]).toMatch(/\w/);
  const q = (await openFile('w.docx', await saveFile(p, 'docx'))).data as DocData;
  expect([q.header, q.footer, notes(q.body)]).toEqual([d.header, d.footer, notes(d.body)]);
});
test('printing numbers notes, links the contents and draws the margins', () => {
  const x = docHtml(doc().body);
  expect(x).toContain('words<sup>1</sup> and more<sup>2</sup>'); expect(x).toContain('<sup>1</sup> The first &lt;note&gt;'); expect(x).toMatch(/<a href="#h-1">A detail.*<h2 id="h-1"/s);
  expect(marginCss(undefined, ['', 'Page {page} of {pages}', 'a"</style>'])).toBe('@bottom-center{content:"Page " counter(page) " of " counter(pages);font:10pt Calibri,Carlito,Arial,sans-serif;color:#444}@bottom-right{content:"a\\22 \\3c /style>";font:10pt Calibri,Carlito,Arial,sans-serif;color:#444}');
});
for (const ext of ['rtf', 'html', 'md', 'txt']) test(`.${ext} takes a document with all of it`, async () => {
  const s = new TextDecoder().decode(await saveFile({ name: 'x', data: doc(), lossy: [] }, ext));
  if (OUT) writeFileSync(`${OUT}/parts.${ext}`, s);
  if (ext !== 'txt') expect(s).toContain('Second'); expect(s).toContain('A detail');
});
