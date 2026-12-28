import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'fs';
import { expect, test } from 'vitest';
import { openFile, saveFile } from '../src/formats';
import { plainText } from '../src/formats/rich';
import { findSlides, replaceSlides } from '../src/slides/find';
import { matcher } from '../src/app/FindBar';
import { newSlide, textEl, type Node, type SlidesData } from '../src/types';

const OUT = process.env.OUT;
if (OUT) mkdirSync(OUT, { recursive: true });
const t = (text: string, bold = false): Node => ({ type: 'text', text, ...(bold ? { marks: [{ type: 'bold' }] } : {}) });
const box = (...content: Node[]) => textEl(100, 100, 400, 60, 24, { doc: { type: 'doc', content: [{ type: 'paragraph', content }] } });
const deck = (): SlidesData => ({ kind: 'slides', w: 1280, h: 720, slides: [
  { ...newSlide('blank'), els: [box(t('First bread'))], notes: 'Say hello\nThen <begin> & go', transition: 'fade' },
  { ...newSlide('blank'), els: [box(t('Second'))], transition: 'push' },
  { ...newSlide('blank'), els: [box({ type: 'slideNum' })], notes: 'Third notes', transition: 'wipe' },
  { ...newSlide('blank'), els: [box(t('Last'))], transition: 'cover' },
] });
const parts = (d: SlidesData) => d.slides.map((s) => [s.notes, s.transition]);
for (const ext of ['pptx', 'odp', 'fodp', 'lop']) test(`notes, transitions and slide numbers survive .${ext}`, async () => {
  const b = await saveFile({ name: 'x', data: deck(), lossy: [] }, ext);
  if (OUT) writeFileSync(`${OUT}/deck.${ext}`, b);
  const p = await openFile('x.' + ext, b), d = p.data as SlidesData;
  expect(parts(d)).toEqual(parts(deck())); expect(p.lossy).toEqual([]);
  expect(JSON.stringify(d.slides[2].els[0].doc)).toContain('"slideNum"');
  // Change, clear, add and copy, then go round again.
  d.slides[0] = { ...d.slides[0], notes: 'New words' }; d.slides[1] = { ...d.slides[1], notes: 'Added', transition: undefined }; d.slides[2] = { ...d.slides[2], notes: undefined, transition: 'cover' };
  d.slides.push({ ...d.slides[0], id: 'copy' });
  const c = await saveFile(p, ext);
  if (OUT) writeFileSync(`${OUT}/deck2.${ext}`, c);
  const q = (await openFile('x.' + ext, c)).data as SlidesData;
  expect(parts(q)).toEqual([['New words', 'fade'], ['Added', undefined], [undefined, 'cover'], [undefined, 'cover'], ['New words', 'fade']]);
});
const theirs = readdirSync('test/fixtures').filter((f) => /\.(pptx|odp)$/.test(f));
for (const f of theirs) test(`notes can be added to ${f}`, async () => {
  const p = await openFile(f, new Uint8Array(readFileSync('test/fixtures/' + f))), d = p.data as SlidesData, ext = f.split('.').pop()!, n = d.slides.map((s) => s.notes);
  d.slides[0] = { ...d.slides[0], notes: 'Mine', transition: 'wipe' };
  const b = await saveFile(p, ext);
  if (OUT) writeFileSync(`${OUT}/noted-${f}`, b);
  const q = (await openFile(f, b)).data as SlidesData;
  expect(n[1]).toBe('Speaker notes'); expect(q.slides.map((s) => s.notes)).toEqual(['Mine', ...n.slice(1)]); expect(q.slides[0].transition).toBe('wipe');
});
test('find and replace works across formatting', () => {
  const d: SlidesData = { ...deck(), slides: [{ ...newSlide('blank'), els: [box(t('Rye br'), t('ead and bread', true), { type: 'slideNum' }, t(' bread'))] }, { ...newSlide('blank'), els: [box(t('BREAD'))] }] };
  const hits = findSlides(d, matcher('bread', false));
  expect(hits.map((h) => [h.slide, h.from])).toEqual([[0, 4], [0, 14], [0, 21], [1, 0]]);
  const one = replaceSlides(d, [hits[1]], 'a longer word');
  expect(plainText(one.slides[0].els[0].doc)).toBe('Rye bread and a longer word# bread\n'); expect(one.slides[1]).toBe(d.slides[1]);
  const all = replaceSlides(d, hits, 'roll');
  expect(all.slides.map((s) => plainText(s.els[0].doc))).toEqual(['Rye roll and roll# roll\n', 'roll\n']);
  expect(all.slides[0].els[0].doc!.content![0].content![1]).toEqual(t(' and roll', true));
  expect(findSlides(replaceSlides(d, hits, ''), matcher('bread', false))).toEqual([]);
});
