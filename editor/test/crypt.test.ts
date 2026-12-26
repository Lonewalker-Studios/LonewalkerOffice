import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'fs';
import { createCipheriv, createDecipheriv, createHash, pbkdf2Sync, randomBytes } from 'crypto';
import { deflateRawSync, inflateRawSync } from 'zlib';
import { argon2id } from '@noble/hashes/argon2.js';
import JSZip from 'jszip';
import { expect, test } from 'vitest';
import { openFile, saveFile } from '../src/formats';
import { blowfish, PasswordError, unlock } from '../src/formats/crypt';
import { newDoc } from '../src/types';

const OUT = process.env.OUT, PW = 'Secret123';
if (OUT) mkdirSync(OUT, { recursive: true });
const dir = 'test/fixtures/locked/';
const has = { w: 'bold', x: '', p: '' } as Record<string, string>;
const show = (p: any) => JSON.stringify(p.data).replace(/"(id|xf|raw|part|src)":("(\\.|[^"\\])*"|\d+)/g, '');

for (const f of readdirSync(dir)) test(`${f} from Office needs its password, opens with it and keeps it when saved`, async () => {
  const b = new Uint8Array(readFileSync(dir + f));
  await expect(openFile(f, b)).rejects.toMatchObject({ wrong: false });
  await expect(openFile(f, b, 'nope')).rejects.toMatchObject({ wrong: true });
  const p = await openFile(f, b, PW), plain = await openFile(f, new Uint8Array(readFileSync('test/fixtures/' + f))).catch(() => null);
  expect(p.password).toBe(PW);
  expect(show(p).length).toBeGreaterThan(500);
  expect(show(p)).toContain(has[f[0]]);
  if (plain) expect(show(p).length / show(plain).length).toBeGreaterThan(0.8);
  const ext = { doc: 'docx', xls: 'xlsx', xlsb: 'xlsx', ppt: 'pptx' }[p.ext] ?? p.ext;
  for (const e of [ext, 'lop']) {
    const s = await saveFile(p, e);
    if (OUT) writeFileSync(`${OUT}/locked-${f.replace('.', '')}.${e}`, s);
    await expect(openFile('x.' + e, s)).rejects.toBeInstanceOf(PasswordError);
    const q = await openFile('x.' + e, s, PW);
    expect(q.ext).toBe(e);
    if (e === 'lop') expect(q.data).toEqual(p.data);
    else expect(show(q).length / show(p).length).toBeGreaterThan(0.7);
  }
}, 60000);
test('files without a password are left alone', async () => {
  const b = await saveFile({ name: 'x', data: newDoc(), lossy: [] }, 'docx');
  expect(await unlock(b)).toBeNull();
});
test('Blowfish matches its published test vector', () => {
  expect(blowfish(new Uint8Array(8))(0, 0)).toEqual([0x4ef99745, 0x6198dd78]);
});

/** Lock an OpenDocument file with Node's own crypto, in the three ways LibreOffice has used. */
async function lockedOdf(kind: 'aes' | 'blowfish' | 'gcm'): Promise<Uint8Array> {
  const plain = await saveFile({ name: 'x', data: { ...newDoc(), body: { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Hidden words' }] }] } }, lossy: [] }, 'odt');
  const z = await JSZip.loadAsync(plain), salt = randomBytes(16), M = 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0';
  const entry = (path: string, size: number, enc: string) => `<m:file-entry m:full-path="${path}" m:media-type="text/xml" m:size="${size}">${enc}</m:file-entry>`;
  const wrap = (x: string) => `<?xml version="1.0"?><m:manifest xmlns:m="${M}" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0">${x}</m:manifest>`;
  const b64 = (b: Uint8Array) => Buffer.from(b).toString('base64');
  if (kind === 'gcm') {
    const iv = randomBytes(12), key = argon2id(Uint8Array.from(createHash('sha256').update(PW).digest()), Uint8Array.from(salt), { t: 3, m: 1024, p: 4, dkLen: 32 }), c = createCipheriv('aes-256-gcm', key, iv);
    const data = Buffer.concat([iv, c.update(plain), c.final(), c.getAuthTag()]), out = new JSZip();
    out.file('mimetype', 'application/vnd.oasis.opendocument.text');
    out.file('encrypted-package', data);
    out.file('META-INF/manifest.xml', wrap(entry('encrypted-package', plain.length, `<m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="${b64(iv)}"/><m:start-key-generation m:start-key-generation-name="http://www.w3.org/2001/04/xmlenc#sha256" m:key-size="32"/><m:key-derivation m:key-derivation-name="urn:org:documentfoundation:names:experimental:office:manifest:argon2id" m:key-size="32" loext:argon2-iterations="3" loext:argon2-memory="1024" loext:argon2-lanes="4" m:salt="${b64(salt)}"/></m:encryption-data>`)));
    return out.generateAsync({ type: 'uint8array' });
  }
  let list = '';
  for (const path of ['content.xml', 'styles.xml']) {
    const raw = await z.file(path)!.async('uint8array'), small = deflateRawSync(raw), aes = kind === 'aes', iv = randomBytes(aes ? 16 : 8);
    const start = createHash(aes ? 'sha256' : 'sha1').update(PW).digest(), key = pbkdf2Sync(start, salt, aes ? 100000 : 1024, aes ? 32 : 16, 'sha1');
    let data: Buffer;
    if (aes) { const c = createCipheriv('aes-256-cbc', key, iv); data = Buffer.concat([c.update(small), c.final()]); }
    else { // cipher feedback over the block function checked below
      const enc = blowfish(key); let reg = Buffer.from(iv); data = Buffer.alloc(small.length);
      for (let o = 0; o < small.length; o += 8) { const [l, r] = enc(reg.readUInt32BE(0), reg.readUInt32BE(4)), k = Buffer.alloc(8); k.writeUInt32BE(l, 0); k.writeUInt32BE(r, 4); for (let i = 0; i < 8 && o + i < small.length; i++) data[o + i] = small[o + i] ^ k[i]; reg = Buffer.from(data.subarray(o, o + 8)); }
    }
    z.file(path, data);
    const sum = createHash(aes ? 'sha256' : 'sha1').update(small.subarray(0, 1024)).digest('base64');
    list += entry(path, raw.length, `<m:encryption-data m:checksum-type="${aes ? M + '#sha256-1k' : 'SHA1/1K'}" m:checksum="${sum}"><m:algorithm m:algorithm-name="${aes ? 'http://www.w3.org/2001/04/xmlenc#aes256-cbc' : 'Blowfish CFB'}" m:initialisation-vector="${b64(iv)}"/>${aes ? '<m:start-key-generation m:start-key-generation-name="http://www.w3.org/2000/09/xmldsig#sha256" m:key-size="32"/>' : ''}<m:key-derivation m:key-derivation-name="PBKDF2"${aes ? ' m:key-size="32"' : ''} m:iteration-count="${aes ? 100000 : 1024}" m:salt="${b64(salt)}"/></m:encryption-data>`);
  }
  z.file('META-INF/manifest.xml', wrap(list));
  return z.generateAsync({ type: 'uint8array' });
}
for (const kind of ['aes', 'blowfish', 'gcm'] as const) test(`OpenDocument locked with ${kind}`, async () => {
  const b = await lockedOdf(kind);
  await expect(openFile('x.odt', b)).rejects.toMatchObject({ wrong: false });
  await expect(openFile('x.odt', b, 'nope')).rejects.toMatchObject({ wrong: true });
  const p = await openFile('x.odt', b, PW);
  expect(JSON.stringify(p.data)).toContain('Hidden words');
  for (const e of ['odt', 'fodt']) {
    const s = await saveFile(p, e);
    if (e === 'odt') { await expect(openFile('x.odt', s, 'nope')).rejects.toMatchObject({ wrong: true }); expect(s.length).toBeGreaterThan(500); }
    expect(JSON.stringify((await openFile('x.' + e, s, PW)).data)).toContain('Hidden words');
  }
  // What we write must also open with somebody else's crypto.
  const z = await JSZip.loadAsync(await saveFile(p, 'odt')), m = await z.file('META-INF/manifest.xml')!.async('string'), at = m.indexOf('full-path="content.xml"'), g = (n: string) => Buffer.from(new RegExp(`${n}="([^"]*)"`).exec(m.slice(at))![1], 'base64');
  const key = pbkdf2Sync(createHash('sha256').update(PW).digest(), g('salt'), 100000, 32, 'sha1'), d = createDecipheriv('aes-256-cbc', key, g('initialisation-vector')).setAutoPadding(false), raw = Buffer.concat([d.update(await z.file('content.xml')!.async('uint8array')), d.final()]), small = raw.subarray(0, raw.length - raw[raw.length - 1]);
  expect(createHash('sha256').update(small.subarray(0, 1024)).digest()).toEqual(g('manifest:checksum'));
  expect(inflateRawSync(small).toString()).toContain('Hidden words');
}, 30000);
