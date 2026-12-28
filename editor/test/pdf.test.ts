import { createHash } from 'crypto';
import { readFileSync } from 'fs';
import { beforeAll, expect, test } from 'vitest';
import { openFile, saveFile } from '../src/formats';
import { PasswordError } from '../src/formats/crypt';
import { plainText } from '../src/formats/rich';
import { fontName, pdfToDoc } from '../src/pdf/convert';
import { isPdf, openPdf } from '../src/pdf/lib';
import type { Node } from '../src/types';

// Browsers run this in a worker; here it runs in the same thread.
beforeAll(async () => { (globalThis as any).pdfjsWorker = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs' as string); });
const file = () => new Uint8Array(readFileSync('test/fixtures/r.pdf'));
const all = (n: Node, type: string): Node[] => [...(n.type === type ? [n] : []), ...(n.content ?? []).flatMap((c) => all(c, type))];
const text = (n: Node) => plainText(n).trim();

test('a PDF is told apart by its contents or name', () => {
  expect(isPdf('noname', file())).toBe(true);
  expect(isPdf('a.pdf', new Uint8Array([0x50, 0x4b, 3, 4]))).toBe(false);
  expect(isPdf('a.docx', new Uint8Array([0x50, 0x4b, 3, 4]))).toBe(false);
});

test('a PDF becomes a document with its headings, paragraphs, lists, table and links', async () => {
  const pdf = await openPdf('Report.pdf', file()), { data, words } = await pdfToDoc(pdf);
  pdf.close();
  if (process.env.DUMP) for (const n of data.body.content!) console.log(n.type, JSON.stringify(n.attrs ?? {}), JSON.stringify(n.content).slice(0, 600));
  expect(words).toBe(true);
  expect(pdf.name).toBe('Report');
  expect(data.defaults).toMatchObject({ font: 'Calibri', size: 11 });
  const top = data.body.content!, heads = all(data.body, 'heading').map((h) => [h.attrs!.level, text(h)]);
  expect(heads).toEqual([[1, 'Quarterly report'], [2, 'Figures'], [2, 'Two columns'], [2, 'Last page']]);
  const [one, two] = top.filter((n) => n.type === 'paragraph').map(text);
  expect(one).toBe('This opening paragraph has bold words, italic words and a useful link in the middle, and runs on for long enough that it has to wrap over more than one line of the page.');
  expect(two).toMatch(/^A second, separate paragraph sits here with H2O and a footnote mark1 to check/);
  const marked = (type: string) => all(data.body, 'text').filter((t) => t.marks?.some((m) => m.type === type)).map((t) => t.text!.trim());
  expect(marked('bold')).toContain('bold words');
  expect(marked('italic')).toContain('italic words');
  expect(marked('link')).toEqual(['a useful link']);
  expect(marked('subscript')).toEqual(['2']);
  expect(marked('superscript')).toEqual(['1']);
  const bullets = top.find((n) => n.type === 'bulletList')!, steps = top.find((n) => n.type === 'orderedList')!;
  expect(bullets.content!.map((i) => text(i.content![0]))).toEqual(['First bullet point', 'Second bullet point that is long enough to wrap over onto another line, to make sure that the wrapped part stays with it', 'Third bullet']);
  expect(all(bullets.content![1].content![1], 'listItem').map(text)).toEqual(['Nested point']);
  expect(steps.content!.map(text)).toEqual(['Step one', 'Step two']);
  const rows = all(data.body, 'tableRow').map((r) => r.content!.map(text));
  expect(rows).toEqual([['Region', 'Notes', 'Sales'], ['North', 'Grew strongly through the second half of the year thanks to new shops', '1,200'], ['South', 'Flat', '950'], ['West', 'New region', '310']]);
  expect(top.find((n) => text(n) === 'A centred caption')!.attrs!.textAlign).toBe('center');
  // Columns are read one after the other, and each paragraph is whole.
  expect(top.map(text).filter((t) => t.startsWith('Column paragraph')).map((t) => /paragraph (\d).*End of (\d)\.$/.exec(t)?.slice(1))).toEqual([1, 2, 3, 4, 5].map((n) => [`${n}`, `${n}`]));
  expect(text(data.body)).toContain('中文文本 and Ελληνικά.');
  // Chrome leaves out the code for one joined letter pair at the end.
  expect(text(data.body)).toContain('مرحبا بالعالم هذا نص');
  // The result must survive the app's own formats.
  for (const ext of ['lop', 'docx', 'odt']) {
    const back = await openFile('x.' + ext, await saveFile({ name: 'x', data, lossy: [] }, ext));
    expect(text((back.data as typeof data).body)).toContain('Grew strongly');
  }
});

/** The smallest PDF with a password (40-bit RC4, as in the PDF 1.3 rules). */
function locked(password: string): Uint8Array {
  const rc4 = (key: Uint8Array, d: Uint8Array) => { const s = [...Array(256).keys()], o = new Uint8Array(d.length); let j = 0; for (let i = 0; i < 256; i++) { j = (j + s[i] + key[i % key.length]) & 255; [s[i], s[j]] = [s[j], s[i]]; } j = 0; for (let n = 0, i = 0; n < d.length; n++) { i = (i + 1) & 255; j = (j + s[i]) & 255; [s[i], s[j]] = [s[j], s[i]]; o[n] = d[n] ^ s[(s[i] + s[j]) & 255]; } return o; };
  const md5 = (...b: Uint8Array[]) => { const h = createHash('md5'); b.forEach((x) => h.update(x)); return new Uint8Array(h.digest()); }, hex = (b: Uint8Array) => Buffer.from(b).toString('hex');
  const fill = Buffer.from('28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A', 'hex'), pad = Buffer.concat([Buffer.from(password), fill]).subarray(0, 32), id = Buffer.from('0123456789abcdef');
  const owner = rc4(md5(pad).subarray(0, 5), pad), key = md5(pad, owner, new Uint8Array([252, 255, 255, 255]), id).subarray(0, 5), user = rc4(key, fill);
  const words = rc4(md5(key, new Uint8Array([4, 0, 0, 0, 0])).subarray(0, 10), Buffer.from('BT /F 12 Tf 72 700 Td (Secret words) Tj ET'));
  const objs = ['<</Type/Catalog/Pages 2 0 R>>', '<</Type/Pages/Kids[3 0 R]/Count 1>>', '<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 4 0 R/Resources<</Font<</F 5 0 R>>>>>>', `<</Length ${words.length}>>stream\n${Buffer.from(words).toString('latin1')}\nendstream`, '<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>', `<</Filter/Standard/V 1/R 2/O<${hex(owner)}>/U<${hex(user)}>/P -4>>`];
  let out = '%PDF-1.4\n'; const at = objs.map((o, i) => { const p = out.length; out += `${i + 1} 0 obj${o}endobj\n`; return p; }), x = out.length;
  out += `xref\n0 7\n0000000000 65535 f \n${at.map((p) => `${String(p).padStart(10, '0')} 00000 n \n`).join('')}trailer<</Size 7/Root 1 0 R/Encrypt 6 0 R/ID[<${hex(id)}><${hex(id)}>]>>\nstartxref\n${x}\n%%EOF`;
  return new Uint8Array(Buffer.from(out, 'latin1'));
}
test('a protected PDF asks for its password', async () => {
  const b = locked('Secret123');
  if (process.env.OUT) (await import('fs')).writeFileSync(`${process.env.OUT}/locked.pdf`, b);
  await expect(openPdf('a.pdf', b)).rejects.toMatchObject({ wrong: false });
  await expect(openPdf('a.pdf', b, 'nope')).rejects.toBeInstanceOf(PasswordError);
  await expect(openPdf('a.pdf', b, 'nope')).rejects.toMatchObject({ wrong: true });
  const pdf = await openPdf('a.pdf', b, 'Secret123');
  expect(text((await pdfToDoc(pdf)).data.body)).toBe('Secret words');
  pdf.close();
});
test('damaged files say so', async () => { await expect(openPdf('a.pdf', new TextEncoder().encode('%PDF-1.4 nothing here'))).rejects.toThrow(/damaged/); });
test('font names', () => { expect(['ABCDEF+TimesNewRomanPS-BoldMT', 'ArialMT', 'BCDEEE+Calibri-Light', 'SegoeUI', 'g_d0_f1'].map((n) => fontName(n))).toEqual(['Times New Roman', 'Arial', 'Calibri', 'Segoe UI', 'Arial']); });
test('a repeated header and page numbers stay a header and footer', async () => {
  const objs = ['<</Type/Catalog/Pages 2 0 R>>', '<</Type/Pages/Kids[3 0 R 4 0 R 5 0 R]/Count 3>>', ...[6, 7, 8].map((n) => `<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents ${n} 0 R/Resources<</Font<</F 9 0 R>>>>>>`), ...[1, 2, 3].map((n) => { const x = `BT /F 10 Tf 72 806 Td (Acme 2026) Tj ET BT /F 12 Tf 72 700 Td (Body of part ${n}.) Tj ET BT /F 10 Tf 270 30 Td (Page ${n} of 3) Tj ET`; return `<</Length ${x.length}>>stream\n${x}\nendstream`; }), '<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>'];
  let out = '%PDF-1.4\n'; const at = objs.map((o, i) => { const p = out.length; out += `${i + 1} 0 obj${o}endobj\n`; return p; }), x = out.length;
  out += `xref\n0 10\n0000000000 65535 f \n${at.map((p) => `${String(p).padStart(10, '0')} 00000 n \n`).join('')}trailer<</Size 10/Root 1 0 R>>\nstartxref\n${x}\n%%EOF`;
  const pdf = await openPdf('a.pdf', new TextEncoder().encode(out)), { data } = await pdfToDoc(pdf);
  pdf.close();
  expect([data.header, data.footer]).toEqual([['Acme 2026', '', ''], ['', 'Page {page} of {pages}', '']]);
  expect(text(data.body)).not.toMatch(/Acme|Page/); expect(text(data.body)).toContain('Body of part 3.');
});
