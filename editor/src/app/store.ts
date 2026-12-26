import type { Kind, Project } from '../types';

export interface Recent { name: string; ref: string; kind: Kind | 'pdf'; at: number }
const KEY = 'recent';
export const recents = (): Recent[] => { try { return JSON.parse(localStorage.getItem(KEY) ?? '[]'); } catch { return []; } };
export function addRecent(r: Omit<Recent, 'at'>) { try { localStorage.setItem(KEY, JSON.stringify([{ ...r, at: Date.now() }, ...recents().filter((x) => x.ref !== r.ref)].slice(0, 12))); } catch { /* private mode */ } }
export function dropRecent(ref: string) { try { localStorage.setItem(KEY, JSON.stringify(recents().filter((x) => x.ref !== ref))); } catch { /* private mode */ } }

/** One autosaved draft, so a crash or the phone closing the app doesn't lose work. */
export interface Draft {
  name?: string; project?: Project; ref?: string; ext: string; at: number;
  /** Instead of `project` when the file has a password: a locked .lop. */
  locked?: Uint8Array; lossy?: string[];
}
const db = () => new Promise<IDBDatabase>((ok, no) => { const r = indexedDB.open('lonewalker', 1); r.onupgradeneeded = () => r.result.createObjectStore('draft'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
async function tx<T>(mode: IDBTransactionMode, f: (s: IDBObjectStore) => IDBRequest<T>): Promise<T | undefined> {
  try { const d = await db(); return await new Promise((ok, no) => { const r = f(d.transaction('draft', mode).objectStore('draft')); r.onsuccess = () => { ok(r.result); d.close(); }; r.onerror = () => no(r.error); }); } catch { return undefined; }
}
export const saveDraft = (d: Draft) => tx('readwrite', (s) => s.put(d, 'current'));
export const loadDraft = () => tx<Draft>('readonly', (s) => s.get('current'));
export const clearDraft = () => tx('readwrite', (s) => s.delete('current'));
