/** What the shell around the editor provides: Electron on PC, React Native on phones, or a plain browser. */
import { ALL_EXT } from '../formats';
import { fontCss } from './fonts';
import { tell } from './ui';
import { b64ToBytes, bytesToB64 } from '../formats/xml';

export interface Picked { name: string; bytes: Uint8Array; /** Where to save back to. */ ref?: string }
export interface Host {
  kind: 'electron' | 'mobile' | 'web';
  open(): Promise<Picked | null>;
  openRef(ref: string, name: string): Promise<Picked>;
  save(ref: string, bytes: Uint8Array): Promise<void>;
  saveAs(name: string, bytes: Uint8Array): Promise<{ name: string; ref?: string } | null>;
  /** Missing where the platform can't make PDFs. */
  pdf?(name: string): Promise<boolean>;
  /** The app's version, from the platform's own build files. Missing in a plain browser. */
  version?(): Promise<string | null>;
  /** Download something the user asked for. The page itself has no way onto the network, so opened files don't either. */
  get?(url: string): Promise<Uint8Array>;
  openExternal(url: string): void;
  setDirty(dirty: boolean): void;
  /** Tell the shell whether its Back gesture should be handled by the editor. */
  setInEditor(on: boolean): void;
  onOpenFile(cb: (f: Picked) => void): void;
  onBack(cb: () => void): void;
  /** The window is closing with unsaved work. */
  onClosing(cb: () => void): void;
  close?(): void;
}

declare global {
  interface Window {
    lonewalker?: {
      open(): Promise<Picked | null>; openRef(ref: string): Promise<Picked>; save(ref: string, b: Uint8Array): Promise<void>;
      saveAs(name: string, b: Uint8Array): Promise<{ name: string; ref: string } | null>; pdf(name: string): Promise<boolean>; version(): Promise<string>; get(url: string): Promise<Uint8Array>;
      openExternal(url: string): void; setDirty(d: boolean): void; close(): void;
      onOpenFile(cb: (f: Picked) => void): void; onClosing(cb: () => void): void;
    };
    ReactNativeWebView?: { postMessage(s: string): void };
    __lonewalker?: (msg: any) => void;
  }
}

function electron(): Host {
  const w = window.lonewalker!;
  return { ...w, kind: 'electron', openRef: (r) => w.openRef(r), setInEditor() {}, onBack() {} };
}

function mobile(): Host {
  // The native side already keeps us clear of the notch and system bars.
  document.documentElement.classList.add('native');
  let id = 0;
  const wait = new Map<number, { ok: (v: any) => void; no: (e: Error) => void }>();
  let openCb: ((f: Picked) => void) | null = null, backCb: (() => void) | null = null;
  const early: Picked[] = [];
  const file = (f: any): Picked => ({ name: f.name, ref: f.ref, bytes: b64ToBytes(f.data) });
  const post = (m: object) => window.ReactNativeWebView!.postMessage(JSON.stringify(m));
  window.__lonewalker = (m) => {
    if (m.type === 'reply') { const p = wait.get(m.id); wait.delete(m.id); m.error ? p?.no(new Error(m.error)) : p?.ok(m.value); }
    else if (m.type === 'file') openCb ? openCb(file(m.file)) : early.push(file(m.file));
    else if (m.type === 'back') backCb?.();
    else if (m.type === 'error') tell("Couldn't open this file", m.message);
  };
  const call = (method: string, args: object = {}) => new Promise<any>((ok, no) => { wait.set(++id, { ok, no }); post({ id, method, ...args }); });
  return {
    kind: 'mobile',
    open: async () => { const f = await call('open'); return f && file(f); },
    openRef: async (ref, name) => file(await call('openRef', { ref, name })),
    save: (ref, b) => call('save', { ref, data: bytesToB64(b) }),
    saveAs: (name, b) => call('saveAs', { name, data: bytesToB64(b) }),
    pdf: (name) => {
      // Phones can't print this page itself, so hand over the paper version with the styles it needs.
      const el = document.querySelector<HTMLElement>('.print')!, [width, height, ...margins] = el.dataset.paper!.split(' ').map(Number);
      const csp = document.querySelector('meta[http-equiv]')?.outerHTML ?? '', styles = [...document.querySelectorAll('style')].map((s) => s.outerHTML).join('') + `<style>${fontCss(el.outerHTML)}</style>`;
      return call('pdf', { name, width, height, margins, html: `<!doctype html><html lang="en"><head><meta charset="utf-8">${csp}<meta name="viewport" content="width=device-width, initial-scale=1">${styles}</head><body><div id="root">${el.outerHTML}</div></body></html>` });
    },
    version: () => call('version'),
    get: async (url) => b64ToBytes(await call('get', { url })),
    openExternal: (url) => post({ method: 'openExternal', url }),
    setDirty() {},
    setInEditor: (on) => post({ method: 'inEditor', on }),
    onOpenFile(cb) { openCb = cb; early.splice(0).forEach(cb); post({ method: 'ready' }); },
    onBack(cb) { backCb = cb; },
    onClosing() {},
  };
}

function web(): Host {
  return {
    kind: 'web',
    open: () => new Promise((ok) => {
      const i = document.createElement('input');
      i.type = 'file';
      i.accept = ALL_EXT.map((e) => '.' + e).join(',');
      i.onchange = async () => { const f = i.files?.[0]; ok(f ? { name: f.name, bytes: new Uint8Array(await f.arrayBuffer()) } : null); };
      i.oncancel = () => ok(null);
      i.click();
    }),
    openRef: async () => { throw new Error('Use Open file to pick it again.'); },
    save: async () => {},
    saveAs: async (name, b) => {
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([b as BlobPart]));
      a.download = name;
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 10000);
      return { name };
    },
    pdf: async () => { window.print(); return true; },
    openExternal: (u) => { window.open(u, '_blank', 'noopener'); },
    setDirty(d) { window.onbeforeunload = d ? () => true : null; },
    setInEditor() {}, onOpenFile() {}, onBack() {}, onClosing() {},
  };
}
export const host: Host = window.lonewalker ? electron() : window.ReactNativeWebView ? mobile() : web();
