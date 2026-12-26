import { readFileSync } from 'fs';
import { deflateSync } from 'zlib';
import { expect, test } from 'vitest';
import { download, isFont, parseCss, parseFont, template } from '../src/app/fonts';

const ttf = (n: string) => new Uint8Array(readFileSync(`node_modules/pdfjs-dist/standard_fonts/${n}.ttf`));
const say = (s: string) => new TextEncoder().encode(s);

test('fonts give their own name, weight and slant', () => {
  expect(parseFont(ttf('LiberationSans-Regular'), 'x.ttf')).toMatchObject({ family: 'Liberation Sans', weight: '400', style: 'normal' });
  expect(parseFont(ttf('LiberationSans-BoldItalic'), 'x.ttf')).toMatchObject({ family: 'Liberation Sans', weight: '700', style: 'italic' });
});
test('.woff is read too, and .woff2 goes by its file name', () => {
  const t = ttf('LiberationSans-Bold'), v = new DataView(t.buffer), n = v.getUint16(4), head = Buffer.alloc(44 + n * 20), parts: Buffer[] = [];
  head.write('wOFF'); head.writeUInt16BE(n, 12);
  let at = head.length;
  for (let i = 0; i < n; i++) { const e = 12 + i * 16, from = v.getUint32(e + 8), len = v.getUint32(e + 12), z = deflateSync(t.subarray(from, from + len)), d = z.length < len ? z : Buffer.from(t.subarray(from, from + len)); head.set(t.subarray(e, e + 4), 44 + i * 20); head.writeUInt32BE(at, 48 + i * 20); head.writeUInt32BE(d.length, 52 + i * 20); head.writeUInt32BE(len, 56 + i * 20); parts.push(d); at += d.length; }
  expect(parseFont(new Uint8Array(Buffer.concat([head, ...parts])), 'x.woff')).toMatchObject({ family: 'Liberation Sans', weight: '700' });
  expect(parseFont(say('wOF2....'), 'OpenSans-SemiBoldItalic.woff2')).toMatchObject({ family: 'Open Sans', weight: '600', style: 'italic' });
  expect(parseFont(say('wOF2....'), 'Lora.woff2')).toMatchObject({ family: 'Lora', weight: '400', style: 'normal' });
});
test('other files are refused', () => {
  expect(isFont(say('<html>'))).toBe(false);
  expect(() => parseFont(say('hello there'), 'a.ttf')).toThrow(/isn't a font/);
  expect(() => parseFont(say('ttcf....'), 'a.ttc')).toThrow(/several fonts/);
});
test('stylesheets', () => {
  const css = `/* latin */ @font-face { font-family: 'My Font'; font-style: italic; font-weight: 100 900; src: url(a.woff2) format('woff2'), url("b.ttf") format('truetype'); unicode-range: U+0000-00FF; }
    @font-face{font-family:"My Font";font-weight:bold;src:url(data:font/ttf;base64,AAEAAA==)}@font-face{font-family:Old;src:url(x.eot)}`;
  expect(parseCss(css, 'https://f.example/css/all.css')).toEqual([
    { family: 'My Font', style: 'italic', weight: '100 900', range: 'U+0000-00FF', src: 'https://f.example/css/b.ttf' },
    { family: 'My Font', style: 'normal', weight: '700', range: undefined, src: 'data:font/ttf;base64,AAEAAA==' },
  ]);
});
test('sources', async () => {
  const own = (url: string) => template({ id: 'own', url });
  expect(own('fonts.example.com')).toBe('https://fonts.example.com/css2?family={name}');
  expect(own('https://x.example/get/{name}.ttf')).toBe('https://x.example/get/{name}.ttf');
  expect(own('https://x.example/one.woff2')).toBe('https://x.example/one.woff2');
  expect(() => own('http://x.example')).toThrow(/https/);
  expect(() => own('')).toThrow(/valid/);
  const asked: string[] = [], get = async (u: string) => { asked.push(u); return u.endsWith('.ttf') ? ttf('LiberationSans-Regular') : say(`@font-face{font-family:'Open Sans';src:url(/f/1.ttf)}`); };
  expect(await download({ id: 'google', url: '' }, 'Open Sans', get)).toMatchObject([{ family: 'Open Sans', weight: '400' }]);
  expect(asked).toEqual(['https://fonts.googleapis.com/css2?family=Open+Sans:ital,wght@0,400;0,700;1,400;1,700', 'https://fonts.googleapis.com/f/1.ttf']);
  expect(await download({ id: 'own', url: 'https://x.example/{name}.ttf' }, 'Any', get)).toMatchObject([{ family: 'Liberation Sans' }]);
  await expect(download({ id: 'own', url: 'https://x.example/page' }, '', async () => say('<html>'))).rejects.toThrow(/No font/);
});
