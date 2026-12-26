import { cbc, ecb, gcm } from '@noble/ciphers/aes.js';
import { argon2id } from '@noble/hashes/argon2.js';
import { hmac } from '@noble/hashes/hmac.js';
import { md5, sha1 } from '@noble/hashes/legacy.js';
import { pbkdf2 } from '@noble/hashes/pbkdf2.js';
import { sha256, sha384, sha512 } from '@noble/hashes/sha2.js';
import JSZip from 'jszip';
import { deflateRaw, inflateRaw } from 'pako';
import * as XLSX from 'xlsx';
import { all, attr, b64ToBytes, bytesToB64, docToXml, kid, kids, num, parseXml } from './xml';

/** Thrown when a file needs a password; `wrong` if the one given didn't fit. */
export class PasswordError extends Error {
  constructor(public wrong: boolean) { super(wrong ? "That password didn't work." : 'This file is protected with a password.'); }
}

type Hash = typeof sha1 | typeof sha512;
const HASH: Record<string, any> = { MD5: md5, SHA1: sha1, 'SHA-1': sha1, SHA256: sha256, 'SHA-256': sha256, SHA384: sha384, 'SHA-384': sha384, SHA512: sha512, 'SHA-512': sha512 };
const cat = (...a: Uint8Array[]) => { const o = new Uint8Array(a.reduce((n, x) => n + x.length, 0)); let p = 0; for (const x of a) { o.set(x, p); p += x.length; } return o; };
const le32 = (n: number) => new Uint8Array([n, n >>> 8, n >>> 16, n >>> 24]);
const utf16 = (s: string) => { const o = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); o[i * 2] = c; o[i * 2 + 1] = c >> 8; } return o; };
const fit = (b: Uint8Array, n: number, pad = 0x36) => { if (b.length >= n) return b.slice(0, n); const o = new Uint8Array(n).fill(pad); o.set(b); return o; };
const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((x, i) => x === b[i]);
const random = (n: number) => crypto.getRandomValues(new Uint8Array(n));
const aes = (key: Uint8Array, iv: Uint8Array) => cbc(key, iv, { disablePadding: true });
const whole = (b: Uint8Array, n: number) => (b.length % n ? b.subarray(0, b.length - (b.length % n)) : b);
const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);

/** A keystream that can be asked for any position. */
function rc4(key: Uint8Array) {
  const s = new Uint8Array(256).map((_, i) => i);
  for (let i = 0, j = 0; i < 256; i++) { j = (j + s[i] + key[i % key.length]) & 255; const t = s[i]; s[i] = s[j]; s[j] = t; }
  let i = 0, j = 0;
  return () => { i = (i + 1) & 255; j = (j + s[i]) & 255; const t = s[i]; s[i] = s[j]; s[j] = t; return s[(s[i] + s[j]) & 255]; };
}
const xor = (b: Uint8Array, key: Uint8Array) => { const k = rc4(key); return b.map((x) => x ^ k()); };

/* ---------- modern Office files (and .lop): an encrypted package inside a compound file ---------- */

const BLOCK = {
  input: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79], value: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e], key: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
  macKey: [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6], macValue: [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33],
};
let spun: { id: string; h: Uint8Array } | null = null;
/** The deliberately slow part of turning a password into a key; the last answer is kept so saving again is quick. */
function spin(H: Hash, salt: Uint8Array, password: string, n: number): Uint8Array {
  const id = [H.outputLen, n, bytesToB64(salt), password].join();
  if (spun?.id === id) return spun.h;
  let h = H(cat(salt, utf16(password)));
  const buf = new Uint8Array(4 + h.length);
  for (let i = 0; i < n; i++) { buf[0] = i; buf[1] = i >>> 8; buf[2] = i >>> 16; buf[3] = i >>> 24; buf.set(h, 4); h = H(buf); }
  spun = { id, h };
  return h;
}
const cfbStream = (c: any, name: string): Uint8Array | undefined => { const f = XLSX.CFB.find(c, '/' + name) ?? XLSX.CFB.find(c, name); return f?.content ? new Uint8Array(f.content as any) : undefined; };

function openPackage(info: Uint8Array, pkg: Uint8Array, password: string): Uint8Array {
  const v = view(info), size = Number(view(pkg).getBigUint64(0, true)), body = pkg.subarray(8);
  if (v.getUint16(0, true) === 4 && v.getUint16(2, true) === 4) {
    const x = parseXml(new TextDecoder().decode(info.subarray(8))).documentElement, kd = kid(x, 'keyData')!, ek = all(x, 'encryptedKey')[0];
    if (!ek) throw new Error('This file is protected in a way that a password alone cannot open.');
    const b = (e: Element, n: string) => b64ToBytes(attr(e, n) ?? ''), H = HASH[attr(ek, 'hashAlgorithm') ?? ''], KH = HASH[attr(kd, 'hashAlgorithm') ?? ''];
    if (!H || !KH || attr(ek, 'cipherAlgorithm') !== 'AES' || attr(kd, 'cipherAlgorithm') !== 'AES' || /CFB/.test(attr(kd, 'cipherChaining') ?? '')) throw new Error('This file uses a kind of password protection that Lonewalker Office does not know.');
    const salt = b(ek, 'saltValue'), h = spin(H, salt, password, num(ek, 'spinCount') ?? 0), bits = (num(ek, 'keyBits') ?? 128) / 8;
    const un = (block: number[], data: Uint8Array) => aes(fit(H(cat(h, new Uint8Array(block))), bits), fit(salt, 16)).decrypt(data);
    const plain = H(un(BLOCK.input, b(ek, 'encryptedVerifierHashInput')).subarray(0, num(ek, 'saltSize')));
    if (!same(plain, un(BLOCK.value, b(ek, 'encryptedVerifierHashValue')).slice(0, plain.length))) throw new PasswordError(true);
    const key = un(BLOCK.key, b(ek, 'encryptedKeyValue')).slice(0, (num(kd, 'keyBits') ?? 128) / 8), ks = b(kd, 'saltValue'), out = new Uint8Array(body.length);
    for (let i = 0, o = 0; o < body.length; i++, o += 4096) out.set(aes(key, fit(KH(cat(ks, le32(i))), 16)).decrypt(whole(body.subarray(o, o + 4096), 16)), o);
    return out.slice(0, size);
  }
  if (v.getUint16(2, true) !== 2) throw new Error('This file uses a kind of password protection that Lonewalker Office does not know.');
  const hs = v.getUint32(8, true), flags = v.getUint32(12, true), bits = v.getUint32(12 + 16, true) || 128, at = 12 + hs;
  if (!(flags & 0x20)) throw new Error('This file uses a kind of password protection that Lonewalker Office does not know.');
  const salt = info.slice(at + 4, at + 20), h = sha1(cat(spin(sha1, salt, password, 50000), le32(0)));
  const derive = (c: number) => { const p = new Uint8Array(64).fill(c); h.forEach((x, i) => (p[i] ^= x)); return sha1(p); };
  const key = cat(derive(0x36), derive(0x5c)).slice(0, bits / 8), E = ecb(key, { disablePadding: true });
  if (!same(sha1(E.decrypt(info.slice(at + 20, at + 36))), E.decrypt(info.slice(at + 40, at + 72)).slice(0, 20))) throw new PasswordError(true);
  return E.decrypt(whole(body, 16)).slice(0, size);
}

let saltFor: { password: string; salt: Uint8Array } | null = null;
/** Lock any file the way current Office does: AES-256 with SHA-512. */
export function lockPackage(data: Uint8Array, password: string): Uint8Array {
  if (saltFor?.password !== password) saltFor = { password, salt: random(16) };
  const salt = saltFor.salt, ks = random(16), key = random(32), h = spin(sha512, salt, password, 100000);
  const en = (block: number[], d: Uint8Array) => bytesToB64(aes(sha512(cat(h, new Uint8Array(block))).slice(0, 32), salt).encrypt(d));
  const seg = (iv: Uint8Array, d: Uint8Array) => aes(key, sha512(cat(ks, iv)).slice(0, 16)).encrypt(fit(d, Math.ceil(d.length / 16) * 16, 0));
  const body = new Uint8Array(8 + Math.ceil(data.length / 16) * 16);
  view(body).setBigUint64(0, BigInt(data.length), true);
  for (let i = 0, o = 0; o < data.length; i++, o += 4096) body.set(seg(le32(i), data.subarray(o, o + 4096)), 8 + o);
  const check = random(16), mac = random(64), b64 = bytesToB64;
  const alg = 'saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"';
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"><keyData ${alg} saltValue="${b64(ks)}"/><dataIntegrity encryptedHmacKey="${b64(seg(new Uint8Array(BLOCK.macKey), mac))}" encryptedHmacValue="${b64(seg(new Uint8Array(BLOCK.macValue), hmac(sha512, mac, body)))}"/><keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="100000" ${alg} saltValue="${b64(salt)}" encryptedVerifierHashInput="${en(BLOCK.input, check)}" encryptedVerifierHashValue="${en(BLOCK.value, sha512(check))}" encryptedKeyValue="${en(BLOCK.key, key)}"/></keyEncryptor></keyEncryptors></encryption>`;
  const c = XLSX.CFB.utils.cfb_new() as any;
  XLSX.CFB.utils.cfb_del(c, '/\u0001Sh33tJ5');
  XLSX.CFB.utils.cfb_add(c, '/EncryptionInfo', cat(new Uint8Array([4, 0, 4, 0, 0x40, 0, 0, 0]), new TextEncoder().encode(xml)) as any);
  XLSX.CFB.utils.cfb_add(c, '/EncryptedPackage', body as any);
  return new Uint8Array(XLSX.CFB.write(c, { type: 'array' } as any) as any);
}

/* ---------- Office 97-2003 ---------- */

/** Read an RC4 header; the result gives the key for each block. */
function rc4Keys(h: Uint8Array, password: string): (block: number) => Uint8Array {
  const v = view(h), major = v.getUint16(0, true), minor = v.getUint16(2, true);
  let key: (n: number) => Uint8Array, check: Uint8Array, hash: Uint8Array, H: any;
  if (major === 1 && minor === 1) {
    H = md5; check = h.slice(20, 36); hash = h.slice(36, 52);
    const part = cat(md5(utf16(password)).slice(0, 5), h.slice(4, 20)), h1 = md5(cat(...Array(16).fill(part))).slice(0, 5);
    key = (n) => md5(cat(h1, le32(n)));
  } else if (minor === 2) {
    const hs = v.getUint32(8, true), bits = v.getUint32(12 + 16, true) || 40, at = 12 + hs, h0 = sha1(cat(h.slice(at + 4, at + 20), utf16(password)));
    H = sha1; check = h.slice(at + 20, at + 36); hash = h.slice(at + 40, at + 60);
    key = (n) => { const k = sha1(cat(h0, le32(n))).slice(0, bits / 8); return bits === 40 ? fit(k, 16, 0) : k; };
  } else throw new Error('This file uses a kind of password protection that Lonewalker Office does not know.');
  const d = xor(cat(check, hash), key(0));
  if (!same(H(d.subarray(0, 16)), d.slice(16))) throw new PasswordError(true);
  return key;
}
/** Decrypt a stream whose key changes every `size` bytes; `plain` marks bytes that were never encrypted. */
function blocks(b: Uint8Array, key: (n: number) => Uint8Array, size: number, plain?: (i: number) => boolean): Uint8Array {
  const out = b.slice();
  for (let o = 0, n = 0; o < b.length; o += size, n++) { const k = rc4(key(n)); for (let i = o; i < Math.min(b.length, o + size); i++) { const x = k(); if (!plain?.(i)) out[i] = b[i] ^ x; } }
  return out;
}
const put = (c: any, name: string, b: Uint8Array) => { const f = XLSX.CFB.find(c, '/' + name) ?? XLSX.CFB.find(c, name); (f as any).content = b; (f as any).size = b.length; };
const packed = (c: any) => new Uint8Array(XLSX.CFB.write(c, { type: 'array' } as any) as any);

function openXls(c: any, name: string, wb: Uint8Array, at: number, password: string): Uint8Array {
  const v = view(wb), out = wb.slice(), len = v.getUint16(at + 2, true), kind = v.getUint16(at + 4, true);
  const clear = new Uint8Array(wb.length);
  for (let o = 0; o + 4 <= wb.length; ) {
    const t = v.getUint16(o, true), l = v.getUint16(o + 2, true);
    clear.fill(1, o, o + 4);
    // These records are never encrypted; BoundSheet only keeps its position readable.
    if ([0x809, 0x2f, 0x194, 0x195, 0xe1, 0x196, 0x138].includes(t)) clear.fill(1, o + 4, o + 4 + l); else if (t === 0x85) clear.fill(1, o + 4, o + 8);
    o += 4 + l;
  }
  if (kind === 0) {
    // The old XOR scrambling.
    const arr = xorArray(password);
    if (v.getUint16(at + 6, true) !== arr.key || v.getUint16(at + 8, true) !== arr.check) throw new PasswordError(true);
    for (let o = 0; o + 4 <= wb.length; ) { const l = v.getUint16(o + 2, true); for (let i = 0; i < l; i++) { const p = o + 4 + i; if (p < wb.length && !clear[p]) { const x = wb[p] ^ arr.pad[(o + 4 + l + i) % 16]; out[p] = ((x >> 5) | (x << 3)) & 255; } } o += 4 + l; }
  } else out.set(blocks(wb, rc4Keys(wb.slice(at + 6, at + 4 + len), password), 1024, (i) => !!clear[i]));
  // Positions in the file are absolute, so blank the marker record instead of removing it.
  out[at] = 0x5c; out[at + 1] = 0; out.fill(0x20, at + 4, at + 4 + len);
  put(c, name, out);
  return packed(c);
}
const XOR_INIT = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3];
const XOR_PAD = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00];
const XOR_MATRIX = 'AEFC4DD99BB227454E8A9D142A097B61F6C2FDA5EB6BC6F79DCF2BBF45638AC605AD0B5A16B42D685AD0037506EA0DD41BA837506EA0DD40D849A0B35147A28E553DAA7A44D56F45DE8AAD354A4B9496390D721AEB23C6679CEF29FF53FEA7FC5FD947D38FA60F6D1EDA3DB47B68F6D0B86160E3C1C693AD377B6EF6DDEC45A08B4006A10D421A8435086A10AA5144838906022D045A08B4116876B4ED68CAF185C31BA7374E6E9C37306E60DCC0A9A1436386C61DAD33316662CCC489A9037306E60DCC10212042408481081231246248C4';
function xorArray(password: string) {
  const p = [...password.slice(0, 15)].map((ch) => { const c = ch.charCodeAt(0); return c & 255 || c >> 8; }), n = p.length;
  const m = Array.from({ length: 105 }, (_, i) => parseInt(XOR_MATRIX.slice(i * 4, i * 4 + 4), 16));
  let key = XOR_INIT[Math.max(0, n - 1)], e = 104;
  for (let i = n - 1; i >= 0; i--) { let ch = p[i]; for (let k = 0; k < 7; k++, e--) { if (ch & 64) key ^= m[e]; ch <<= 1; } }
  let check = 0;
  for (const c of [n, ...p].reverse()) check = (((check >> 14) & 1) | ((check << 1) & 0x7fff)) ^ c;
  const lo = key & 255, hi = key >> 8, ror = (a: number, b: number) => { const x = a ^ b; return ((x >> 1) | (x << 7)) & 255; };
  const src = [...p, ...XOR_PAD].slice(0, 16);
  return { key, check: check ^ 0xce4b, pad: src.map((x, i) => ror(x, i % 2 ? hi : lo)) };
}
function openDoc(c: any, wd: Uint8Array, password: string): Uint8Array {
  const v = view(wd), flags = v.getUint16(10, true), table = flags & 0x200 ? '1Table' : '0Table', t = cfbStream(c, table);
  if (!t || flags & 0x8000) throw new Error('This file uses a very old kind of password protection. Save it again in Word with a password, or without one, then open it here.');
  const key = rc4Keys(t.slice(0, v.getUint32(14, true)), password), out = blocks(wd, key, 512, (i) => i < 0x44);
  view(out).setUint16(10, flags & ~0x100, true); view(out).setUint32(14, 0, true);
  put(c, 'WordDocument', out); put(c, table, blocks(t, key, 512));
  const d = cfbStream(c, 'Data');
  if (d) put(c, 'Data', blocks(d, key, 512));
  return packed(c);
}
function openPpt(c: any, cu: Uint8Array, password: string): Uint8Array {
  const s = cfbStream(c, 'PowerPoint Document')!, v = view(s), u32 = (o: number) => v.getUint32(o, true), persist = new Map<number, number>();
  let session = 0;
  for (let o = view(cu).getUint32(16, true), n = 0; o && n < 1000; n++) {
    if (v.getUint16(o + 2, true) !== 4085) break;
    if (!session && u32(o + 4) >= 32) session = u32(o + 8 + 28);
    const d = u32(o + 8 + 12), end = d + 8 + u32(d + 4);
    for (let p = d + 8; p < end; ) { const h = u32(p); p += 4; for (let i = 0; i < h >>> 20; i++, p += 4) if (!persist.has((h & 0xfffff) + i)) persist.set((h & 0xfffff) + i, u32(p)); }
    o = u32(o + 8 + 8);
  }
  const at = persist.get(session);
  if (!session || at == null) throw new Error('This file is damaged and could not be opened.');
  const key = rc4Keys(s.slice(at + 8, at + 8 + u32(at + 4)), password), out = s.slice();
  for (const [id, o] of persist) if (id !== session) { const k = key(id), l = view(xor(s.slice(o, o + 8), k)).getUint32(4, true); out.set(xor(s.slice(o, o + 8 + l), k), o); }
  const pics = cfbStream(c, 'Pictures');
  if (pics) {
    // Every field of a picture record starts the keystream over.
    const k0 = key(0), pv = view(pics), un = (o: number, n: number) => { n = Math.max(0, Math.min(n, pics.length - o)); pics.set(xor(pics.slice(o, o + n), k0), o); return o + n; };
    const blip = (o: number, inst: number, type: number, end: number) => { for (let i = [0x217, 0x3d5, 0x46b, 0x543, 0x6e1, 0x6e3, 0x6e5, 0x7a9].includes(inst) ? 2 : 1; i > 0; i--) o = un(o, 16); o = un(o, type >= 0xf01a && type <= 0xf01c ? 34 : 1); un(o, end - o); };
    for (let o = 0; o + 8 <= pics.length; ) {
      un(o, 8);
      let inst = pv.getUint16(o, true) >> 4, type = pv.getUint16(o + 2, true); const end = o + 8 + pv.getUint32(o + 4, true);
      o += 8;
      if (type === 0xf007) {
        for (const n of [1, 1, 16, 2, 4, 4, 4, 1, 1, 1, 1]) o = un(o, n);
        const nm = pics[o - 3];
        if (nm) o = un(o, nm);
        if (o + 8 <= end) { un(o, 8); inst = pv.getUint16(o, true) >> 4; type = pv.getUint16(o + 2, true); blip(o + 8, inst, type, end); }
      } else blip(o, inst, type, end);
      o = end;
    }
    put(c, 'Pictures', pics);
  }
  const cur = cu.slice();
  view(cur).setUint32(12, 0xe391c05f, true);
  put(c, 'PowerPoint Document', out); put(c, 'Current User', cur);
  return packed(c);
}

/* ---------- LibreOffice ---------- */

const MF = 'META-INF/manifest.xml';
const algo = (s: string | null) => (s ?? '').replace(/^.*#/, '').toLowerCase();
const odfKeys = new Map<string, Uint8Array>();
function odfKey(e: Element, password: string): Uint8Array {
  const sk = kid(e, 'start-key-generation'), kd = kid(e, 'key-derivation')!, H = /256/.test(attr(sk, 'start-key-generation-name') ?? '') ? sha256 : sha1;
  const salt = b64ToBytes(attr(kd, 'salt') ?? ''), size = num(kd, 'key-size') ?? 16, name = attr(kd, 'key-derivation-name') ?? '', it = num(kd, 'iteration-count') ?? 0;
  const id = [password, H.outputLen, bytesToB64(salt), size, name, it].join();
  let k = odfKeys.get(id);
  if (!k) {
    const start = H(new TextEncoder().encode(password));
    k = /argon2/i.test(name) ? argon2id(start, salt, { t: num(kd, 'argon2-iterations') ?? 3, m: num(kd, 'argon2-memory') ?? 65536, p: num(kd, 'argon2-lanes') ?? 4, dkLen: size }) : pbkdf2(sha1, start, salt, { c: it || 1024, dkLen: size });
    if (odfKeys.size > 50) odfKeys.clear();
    odfKeys.set(id, k);
  }
  return k;
}
function odfOpen(b: Uint8Array, e: Element, password: string): Uint8Array {
  const al = kid(e, 'algorithm')!, name = algo(attr(al, 'algorithm-name')), iv = b64ToBytes(attr(al, 'initialisation-vector') ?? ''), key = odfKey(e, password);
  let out: Uint8Array;
  if (/gcm/.test(name)) {
    const lead = same(b.slice(0, iv.length), iv) ? iv.length : 0;
    try { out = gcm(key, iv).decrypt(b.subarray(lead)); } catch { throw new PasswordError(true); }
    if (out[0] === 0x50 && out[1] === 0x4b) return out;
  } else if (/blowfish/.test(name)) out = blowfishCfb(key, iv, b);
  else {
    out = aes(key, iv).decrypt(whole(b, 16));
    const pad = out[out.length - 1];
    if (pad >= 1 && pad <= 16) out = out.subarray(0, out.length - pad);
  }
  const type = (attr(e, 'checksum-type') ?? '').toLowerCase(), want = b64ToBytes(attr(e, 'checksum') ?? '');
  if (want.length && type) { const H = /256/.test(type) ? sha256 : sha1; if (!same(H(/1k/.test(type) ? out.subarray(0, 1024) : out), want)) throw new PasswordError(true); }
  try { const r = inflateRaw(out); if (!r) throw 0; return r; } catch { throw new PasswordError(true); }
}
async function openOdf(z: JSZip, mf: Document, password: string): Promise<Uint8Array> {
  const root = mf.documentElement, whole1 = z.file('encrypted-package');
  for (const e of kids(root, 'file-entry')) {
    const enc = kid(e, 'encryption-data'), path = attr(e, 'full-path') ?? '', f = z.file(path);
    if (!enc || !f) continue;
    const data = odfOpen(await f.async('uint8array'), enc, password);
    if (whole1 && path === 'encrypted-package') return data;
    z.file(path, data, { createFolders: false });
    enc.remove();
  }
  z.file(MF, docToXml(mf), { createFolders: false });
  return z.generateAsync({ type: 'uint8array', compression: 'STORE' });
}
let odfSalt: { password: string; salt: Uint8Array } | null = null;
/** Lock an OpenDocument file the way LibreOffice does: AES-256, every part on its own. */
export async function lockOdf(data: Uint8Array, password: string): Promise<Uint8Array> {
  if (odfSalt?.password !== password) odfSalt = { password, salt: random(16) };
  const z = await JSZip.loadAsync(data), out = new JSZip(), mf = parseXml(await z.file(MF)!.async('string')), root = mf.documentElement, ns = root.namespaceURI!;
  out.file('mimetype', await z.file('mimetype')!.async('uint8array'), { compression: 'STORE' });
  const el = (up: Element, name: string, a: Record<string, string>) => { const e = mf.createElementNS(ns, 'manifest:' + name); for (const [k, v] of Object.entries(a)) e.setAttributeNS(ns, 'manifest:' + k, v); up.appendChild(e); return e; };
  for (const e of kids(root, 'file-entry')) {
    const path = attr(e, 'full-path') ?? '', f = z.file(path);
    if (!f) continue;
    const plain = await f.async('uint8array'), small = deflateRaw(plain), iv = random(16), n = 16 - (small.length % 16), padded = new Uint8Array(small.length + n);
    padded.set(small); padded[padded.length - 1] = n;
    e.setAttributeNS(ns, 'manifest:size', String(plain.length));
    const enc = el(e, 'encryption-data', { 'checksum-type': 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k', checksum: bytesToB64(sha256(padded.subarray(0, small.length).slice(0, 1024))) });
    el(enc, 'algorithm', { 'algorithm-name': 'http://www.w3.org/2001/04/xmlenc#aes256-cbc', 'initialisation-vector': bytesToB64(iv) });
    el(enc, 'start-key-generation', { 'start-key-generation-name': 'http://www.w3.org/2000/09/xmldsig#sha256', 'key-size': '32' });
    el(enc, 'key-derivation', { 'key-derivation-name': 'PBKDF2', 'key-size': '32', 'iteration-count': '100000', salt: bytesToB64(odfSalt.salt) });
    out.file(path, aes(odfKey(enc, password), iv).encrypt(padded), { compression: 'STORE', createFolders: false });
  }
  out.file(MF, docToXml(mf), { createFolders: false, compression: 'DEFLATE' });
  return out.generateAsync({ type: 'uint8array' });
}

/** Blowfish starts from the binary digits of pi, so work those out instead of carrying the 4 KB table. */
let piWords: Uint32Array | null = null;
function pi(): Uint32Array {
  if (piWords) return piWords;
  const bits = 1042n * 32n + 64n, one = 1n << bits;
  const atan = (x: bigint) => { let t = one / x, s = t; const q = x * x; for (let n = 3n, g = -1n; t; n += 2n, g = -g) { t /= q; s += (g * t) / n; } return s; };
  const h = ((16n * atan(5n) - 4n * atan(239n)) & (one - 1n)).toString(16).padStart(Number(bits) / 4, '0');
  return (piWords = Uint32Array.from({ length: 1042 }, (_, i) => parseInt(h.slice(i * 8, i * 8 + 8), 16)));
}
export function blowfish(key: Uint8Array): (l: number, r: number) => [number, number] {
  const w = pi(), P = w.slice(0, 18), S = w.slice(18);
  for (let i = 0, k = 0; i < 18; i++) { let d = 0; for (let j = 0; j < 4; j++) d = (d << 8) | key[k++ % key.length]; P[i] ^= d; }
  const enc = (l: number, r: number): [number, number] => {
    for (let i = 0; i < 16; i++) { l = (l ^ P[i]) >>> 0; r = (r ^ (((((S[l >>> 24] + S[256 + ((l >>> 16) & 255)]) >>> 0) ^ S[512 + ((l >>> 8) & 255)]) >>> 0) + S[768 + (l & 255)])) >>> 0; [l, r] = [r, l]; }
    return [(r ^ P[17]) >>> 0, (l ^ P[16]) >>> 0];
  };
  let l = 0, r = 0;
  for (let i = 0; i < 18; i += 2) { [l, r] = enc(l, r); P[i] = l; P[i + 1] = r; }
  for (let i = 0; i < 1024; i += 2) { [l, r] = enc(l, r); S[i] = l; S[i + 1] = r; }
  return enc;
}
function blowfishCfb(key: Uint8Array, iv: Uint8Array, b: Uint8Array): Uint8Array {
  const enc = blowfish(key), out = new Uint8Array(b.length), reg = fit(iv, 8, 0), v = view(reg);
  for (let o = 0; o < b.length; o += 8) {
    const [l, r] = enc(v.getUint32(0), v.getUint32(4)), ks = new Uint8Array(8);
    view(ks).setUint32(0, l); view(ks).setUint32(4, r);
    for (let i = 0; i < 8 && o + i < b.length; i++) { out[o + i] = b[o + i] ^ ks[i]; reg[i] = b[o + i]; }
  }
  return out;
}

/* ---------- entry point ---------- */

/** Excel locks some workbooks with this built-in password; nobody should be asked for it. */
const EXCEL_DEFAULT = 'VelvetSweatshop';

/** Take the password off a file. Returns null if it has none. */
export async function unlock(b: Uint8Array, password?: string): Promise<{ bytes: Uint8Array; password?: string } | null> {
  if (b[0] === 0x50 && b[1] === 0x4b) {
    let z: JSZip;
    try { z = await JSZip.loadAsync(b); } catch { return null; }
    const m = await z.file(MF)?.async('string');
    if (!m || !/encryption-data/.test(m)) return null;
    if (password == null) throw new PasswordError(false);
    return { bytes: await openOdf(z, parseXml(m), password), password };
  }
  if (b[0] !== 0xd0 || b[1] !== 0xcf) return null;
  let c: any;
  try { c = XLSX.CFB.read(b, { type: 'array' } as any); } catch { return null; }
  let run: ((p: string) => Uint8Array) | null = null, excel = false;
  const info = cfbStream(c, 'EncryptionInfo'), pkg = cfbStream(c, 'EncryptedPackage');
  if (info && pkg) { excel = true; run = (p) => openPackage(info, pkg, p); }
  const wd = cfbStream(c, 'WordDocument');
  if (!run && wd && view(wd).getUint16(10, true) & 0x100) run = (p) => openDoc(c, wd, p);
  const cu = cfbStream(c, 'Current User');
  if (!run && cu && cu.length >= 20 && view(cu).getUint32(12, true) === 0xf3d1c4df) run = (p) => openPpt(c, cu, p);
  const name = cfbStream(c, 'Workbook') ? 'Workbook' : 'Book', wb = cfbStream(c, name);
  if (!run && wb) {
    const v = view(wb);
    for (let o = 0, n = 0; o + 4 <= wb.length && n < 40; n++) { if (v.getUint16(o, true) === 0x2f) { const at = o; excel = true; run = (p) => openXls(c, name, wb, at, p); break; } o += 4 + v.getUint16(o + 2, true); }
  }
  if (!run) return null;
  if (excel && password == null) { try { return { bytes: run(EXCEL_DEFAULT) }; } catch (e) { if (!(e instanceof PasswordError)) throw e; } }
  if (password == null) throw new PasswordError(false);
  return { bytes: run(password), password };
}
