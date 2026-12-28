import { ArrowLeft, BookOpen, FilePlus, FileText, FolderOpen, MoreVertical, Presentation, Redo2, Save, Table2, Undo2, X } from 'lucide-react';
import { useCallback, useEffect, useRef, useState } from 'react';
import { ChartAsker } from '../chart/ChartDialog';
import DocEditor from '../doc/DocEditor';
import { canWrite, locks, modern, openFile, SAVE, saveFile } from '../formats';
import { PasswordError } from '../formats/crypt';
import { pdfToDoc } from '../pdf/convert';
import { isPdf, openPdf, type Pdf } from '../pdf/lib';
import PdfView from '../pdf/PdfView';
import SheetEditor from '../sheet/SheetEditor';
import SlidesEditor from '../slides/SlidesEditor';
import { newBook, newDoc, newSlides, type Data, type Kind, type Project } from '../types';
import { FontsDialog } from './FontsDialog';
import { host, type Picked } from './host';
import { PrintView } from './PrintView';
import { addRecent, clearDraft, dropRecent, loadDraft, recents, saveDraft, type Draft } from './store';
import { ask, Asker, Btn, Dialogs, Item, Pop, tell } from './ui';

export interface EditorApi { undo(): void; redo(): void; canUndo: boolean; canRedo: boolean }
export interface EditorProps<T extends Data> { data: T; onChange: (d: T) => void; onApi: (a: EditorApi) => void }
interface Open { key: number; project: Project; ext: string; ref?: string }

export const KINDS: Record<Kind, { name: string; icon: typeof FileText }> = {
  doc: { name: 'Document', icon: FileText }, sheet: { name: 'Spreadsheet', icon: Table2 }, slides: { name: 'Presentation', icon: Presentation },
};
const msg = (e: unknown) => (e instanceof Error ? e.message : String(e)).replace(/^Error invoking remote method '[^']+': (Error: )?/, '');
let keys = 0;

export default function App() {
  const [cur, setCur] = useState<Open | null>(null);
  const [reader, setReader] = useState<Pdf | null>(null);
  const [dirty, setDirty] = useState(false);
  const [busy, setBusy] = useState('');
  const [toast, setToast] = useState('');
  const [draft, setDraft] = useState<Draft | null>(null);
  const [api, setApi] = useState<EditorApi | null>(null);
  const [printing, setPrinting] = useState(false);
  // The editors own fast-changing data; the shell only needs the latest when saving.
  const data = useRef<Data | null>(null), curRef = useRef(cur), dirtyRef = useRef(dirty), timer = useRef<ReturnType<typeof setTimeout>>(undefined);
  curRef.current = cur; dirtyRef.current = dirty;

  useEffect(() => { loadDraft().then((d) => (d?.project || d?.locked) && setDraft(d)); }, []);
  useEffect(() => { host.setDirty(dirty); }, [dirty]);
  useEffect(() => { host.setInEditor(!!cur || !!reader); document.title = cur ? `${dirty ? '• ' : ''}${cur.project.name}` : reader?.name ?? 'Lonewalker Office'; }, [cur, dirty, reader]);
  useEffect(() => () => reader?.close(), [reader]);
  useEffect(() => { if (!toast) return; const t = setTimeout(() => setToast(''), 2600); return () => clearTimeout(t); }, [toast]);

  const project = (): Project => ({ ...curRef.current!.project, data: data.current! });
  const draftNow = useCallback(() => {
    clearTimeout(timer.current);
    const c = curRef.current;
    if (!c || !dirtyRef.current) return;
    const p = project(), rest = { ref: c.ref, ext: c.ext, at: Date.now(), name: p.name };
    // A protected file must not leave a readable copy behind, so its draft is locked too.
    if (!p.password) saveDraft({ ...rest, project: p });
    else saveFile(p, 'lop').then((locked) => { if (curRef.current?.key === c.key && dirtyRef.current) saveDraft({ ...rest, locked, lossy: p.lossy }); }).catch(console.error);
  }, []);
  useEffect(() => { const f = () => document.visibilityState === 'hidden' && draftNow(); document.addEventListener('visibilitychange', f); return () => document.removeEventListener('visibilitychange', f); }, [draftNow]);

  const show = (o: Omit<Open, 'key'>, isDirty = false) => { data.current = o.project.data; setApi(null); setDirty(isDirty); setReader(null); setCur({ ...o, key: ++keys }); };
  const change = useCallback((d: Data) => {
    data.current = d;
    if (!dirtyRef.current) { dirtyRef.current = true; setDirty(true); }
    clearTimeout(timer.current);
    timer.current = setTimeout(draftNow, 4000);
  }, [draftNow]);
  const work = async <T,>(label: string, f: () => Promise<T>): Promise<T | undefined> => {
    setBusy(label);
    await new Promise((r) => setTimeout(r, 30)); // let the label paint
    try { return await f(); } catch (e) { console.error(e); await tell(label === 'Opening' ? "Couldn't open this file" : label === 'Converting' ? "Couldn't convert this PDF" : "Couldn't save", msg(e)); return undefined; } finally { setBusy(''); }
  };

  const create = (kind: Kind) => show({ project: { name: `Untitled ${KINDS[kind].name.toLowerCase()}`, data: kind === 'doc' ? newDoc() : kind === 'sheet' ? newBook() : newSlides(), lossy: [] }, ext: 'lop' });
  /** Open a file, asking for its password as often as it takes. Null if the user gives up. */
  const unlockAndRead = async <T,>(name: string, bytes: Uint8Array, openIt: (name: string, bytes: Uint8Array, password?: string) => Promise<T>): Promise<T | null> => {
    for (let password: string | undefined; ; ) {
      try { return await openIt(name, bytes, password); } catch (e) {
        if (!(e instanceof PasswordError)) throw e;
        setBusy('');
        const a = await ask({ title: e.wrong ? "That password didn't work" : 'Password needed', body: e.wrong ? 'Check capital letters and try again.' : `“${name}” is protected.`, input: { value: '', placeholder: 'Password', label: 'Password', secret: true }, buttons: [{ label: 'Cancel', value: '' }, { label: 'Open', value: 'ok', primary: true }] });
        if (a.value !== 'ok') return null;
        password = a.text;
        setBusy('Opening');
        await new Promise((r) => setTimeout(r, 30));
      }
    }
  };
  const restore = async (d: Draft) => {
    const p = d.project ?? (await work('Opening', () => unlockAndRead(`${d.name}.lop`, d.locked!, openFile)));
    if (!p) return;
    const { ext: _e, ...project } = p as Project & { ext?: string };
    show({ project: d.project ? project : { ...project, name: d.name ?? project.name, lossy: d.lossy ?? [] }, ext: d.ext, ref: d.ref }, true);
    setDraft(null);
  };
  const load = async (f: Picked) => {
    if (isPdf(f.name, f.bytes)) {
      const r = await unlockAndRead(f.name, f.bytes, openPdf);
      if (!r) return;
      clearTimeout(timer.current); setCur(null); setDirty(false); setReader(r);
      if (f.ref) addRecent({ name: f.name, ref: f.ref, kind: 'pdf' });
      return;
    }
    const p = await unlockAndRead(f.name, f.bytes, openFile);
    if (!p) return;
    show({ project: p, ext: p.ext, ref: f.ref });
    if (f.ref) addRecent({ name: f.name, ref: f.ref, kind: p.data.kind });
  };
  /** The PDF itself is never changed; the document becomes a new project. */
  const editPdf = async (r: Pdf) => {
    const made = await work('Converting', () => pdfToDoc(r, (n) => r.doc.numPages > 1 && setBusy(`Converting page ${n} of ${r.doc.numPages}`)));
    if (!made) return;
    show({ project: { name: r.name, data: made.data, password: r.password, lossy: [] }, ext: host.pdf ? 'pdf' : 'lop' }, true);
    if (!made.words) await tell('No text to edit', 'The pages of this PDF are pictures, such as scans, so they were added as pictures.');
  };
  /** The PDF exactly as it was opened, for files that came from another app. */
  const copyPdf = async (r: Pdf) => { const f = await work('Saving', async () => host.saveAs(`${r.name}.pdf`, await r.doc.getData())); if (f) { if (f.ref) addRecent({ name: f.name, ref: f.ref, kind: 'pdf' }); setToast('Saved'); } };
  const open = async () => { const f = await work('Opening', () => host.open()); if (f) await work('Opening', () => load(f)); };
  const openRecent = async (ref: string, name: string) => {
    const ok = await work('Opening', async () => { await load(await host.openRef(ref, name)); return true; });
    if (!ok) { dropRecent(ref); setToast(''); }
  };
  const saved = (name: string, ext: string, ref: string | undefined, p: Project) => {
    if (ref) addRecent({ name, ref, kind: p.data.kind });
    setToast('Saved');
    clearDraft();
  };
  /** Save under a new name or format. A project or an Office file becomes the open file; other formats are just exports. */
  const saveAs = async (ext: string): Promise<boolean> => {
    const p = project(), at = data.current;
    const r = await work('Saving', async () => { const b = await saveFile(p, ext, sheetIndex.current); return { r: await host.saveAs(`${p.name}.${ext}`, b), b }; });
    if (!r?.r) return false;
    const home = !['html', 'md', 'txt', 'csv'].includes(ext);
    if (home) {
      const name = r.r.name.replace(/\.[^.]+$/, '');
      setCur((c) => c && { ...c, ext, ref: r.r!.ref, project: { ...c.project, name, lossy: [] } });
      if (data.current === at) { dirtyRef.current = false; setDirty(false); }
      saved(r.r.name, ext, r.r.ref, p);
    } else setToast(p.password ? 'Exported without the password' : 'Exported');
    return home;
  };
  const save = async (): Promise<boolean> => {
    const c = curRef.current;
    if (!c) return true;
    if (document.activeElement instanceof HTMLInputElement) document.activeElement.blur();
    const kind = c.project.data.kind;
    if (c.ext === 'pdf') return pdf();
    if (!c.ref) return saveAs(canWrite(c.ext) && !['html', 'htm', 'md', 'txt', 'csv', 'tsv'].includes(c.ext) ? c.ext : c.ext === 'lop' ? 'lop' : modern(kind));
    if (!canWrite(c.ext)) {
      const a = await ask({ title: `Save as .${modern(kind)}?`, body: `.${c.ext} is an older format that can be opened but not written. Your original file stays as it is.`, buttons: [{ label: 'Cancel', value: 'no' }, { label: `Save as .${modern(kind)}`, value: 'yes', primary: true }] });
      return a.value === 'yes' ? saveAs(modern(kind)) : false;
    }
    if (c.project.lossy.length) {
      const a = await ask({ title: 'Some things will be lost', body: `Saving over the original will remove its ${c.project.lossy.join(', ')}. Save a copy to keep the original safe.`, buttons: [{ label: 'Overwrite', value: 'over', danger: true }, { label: 'Save a copy', value: 'copy', primary: true }] });
      if (a.value === 'copy') return saveAs(c.ext);
      if (a.value !== 'over') return false;
      setCur((x) => x && { ...x, project: { ...x.project, lossy: [] } });
    }
    if (['csv', 'tsv'].includes(c.ext) && (data.current as any).sheets.length > 1) {
      const a = await ask({ title: 'Only one sheet fits in a .csv file', body: 'Save as .xlsx to keep every sheet.', buttons: [{ label: 'Save this sheet only', value: 'one' }, { label: 'Save as .xlsx', value: 'x', primary: true }] });
      if (a.value === 'x') return saveAs('xlsx');
      if (a.value !== 'one') return false;
    }
    const p = project(), at = data.current;
    const ok = await work('Saving', async () => { await host.save(c.ref!, await saveFile(p, c.ext, sheetIndex.current)); return true; });
    if (!ok) return false;
    if (data.current === at) { dirtyRef.current = false; setDirty(false); }
    saved(`${c.project.name}.${c.ext}`, c.ext, c.ref, p);
    return true;
  };
  /** Ask about unsaved work; true means it's fine to leave. */
  const mayLeave = async (): Promise<boolean> => {
    if (!dirtyRef.current) return true;
    const a = await ask({ title: 'Save changes?', body: `“${curRef.current!.project.name}” has unsaved changes.`, buttons: [{ label: "Don't save", value: 'drop', danger: true }, { label: 'Save', value: 'save', primary: true }] });
    if (a.value === 'save') return save();
    if (a.value === 'drop') { clearTimeout(timer.current); await clearDraft(); return true; }
    return false;
  };
  const home = async () => { if (await mayLeave()) { clearTimeout(timer.current); setCur(null); setReader(null); setDirty(false); setDraft(null); } };
  const pdf = async (): Promise<boolean> => {
    const p = project(), at = data.current;
    setCur((c) => c && { ...c, project: p }); // refresh what PrintView renders
    setPrinting(true);
    await new Promise((r) => setTimeout(r, 150));
    setBusy('Making the PDF');
    try {
      if (!(await host.pdf!(`${p.name}.pdf`)) || host.kind === 'web') return false;
      setToast(p.password ? 'PDF saved without the password' : 'PDF saved');
      // A PDF being edited is safe once it is a PDF again; anything else still needs saving in its own format.
      if (curRef.current?.ext === 'pdf' && data.current === at) { clearTimeout(timer.current); dirtyRef.current = false; setDirty(false); clearDraft(); }
      return true;
    } catch (e) { await tell("Couldn't make the PDF", msg(e)); return false; } finally { setPrinting(false); setBusy(''); }
  };

  const fns = useRef({ save, home, mayLeave, load, open });
  fns.current = { save: !cur && reader ? async () => { await copyPdf(reader); return true; } : save, home, mayLeave, load, open };
  useEffect(() => {
    host.onOpenFile(async (f) => { if (!curRef.current || (await fns.current.mayLeave())) await work('Opening', () => fns.current.load(f)); });
    host.onBack(() => { const v = document.querySelector('.present'); v ? document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' })) : fns.current.home(); });
    host.onClosing(async () => { if (await fns.current.mayLeave()) { host.setDirty(false); host.close?.(); } });
    const key = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
      const k = e.key.toLowerCase();
      if (k === 's') { e.preventDefault(); fns.current.save(); }
      if (k === 'o') { e.preventDefault(); fns.current.mayLeave().then((ok) => { if (ok) fns.current.open(); }); }
    };
    window.addEventListener('keydown', key);
    return () => window.removeEventListener('keydown', key);
  }, []);

  return (
    <>
      {cur ? (
        <div className={`app kind-${cur.project.data.kind}`}>
          <header className="top">
            <Btn icon={ArrowLeft} label="Home" onClick={home} />
            <input className="name" aria-label="File name" value={cur.project.name} readOnly={!!cur.ref} title={cur.ref ? 'Use Save as to rename' : 'Name'} onChange={(e) => { const name = e.target.value.replace(/[\\/:*?"<>|]/g, ''); setCur({ ...cur, project: { ...cur.project, name } }); change(data.current!); }} onKeyDown={(e) => e.key === 'Enter' && e.currentTarget.blur()} />
            <span className="ext">.{cur.ext}</span>
            <span className="grow" />
            <Btn icon={Undo2} label="Undo" disabled={!api?.canUndo} onClick={() => api?.undo()} />
            <Btn icon={Redo2} label="Redo" disabled={!api?.canRedo} onClick={() => api?.redo()} />
            <button type="button" className="big primary save" aria-label={cur.ext === 'pdf' ? 'Save PDF' : dirty || !cur.ref ? 'Save' : 'Saved'} disabled={!!busy} onClick={save}><Save size={17} /><span>{cur.ext === 'pdf' ? 'Save PDF' : dirty || !cur.ref ? 'Save' : 'Saved'}</span></button>
            <Pop icon={MoreVertical} label="More">
              {(close) => (
                <>
                  <h3>Save as</h3>
                  {SAVE[cur.project.data.kind].map((f) => <Item key={f.ext} onClick={() => { close(); saveAs(f.ext); }}>{f.name} <small>.{f.ext}</small></Item>)}
                  {host.pdf && <Item onClick={() => { close(); pdf(); }}>PDF <small>.pdf</small></Item>}
                </>
              )}
            </Pop>
          </header>
          {cur.project.data.kind === 'doc' && <DocEditor key={cur.key} data={cur.project.data} onChange={change} onApi={setApi} />}
          {cur.project.data.kind === 'sheet' && <SheetEditor key={cur.key} data={cur.project.data} onChange={change} onApi={setApi} />}
          {cur.project.data.kind === 'slides' && <SlidesEditor key={cur.key} data={cur.project.data} onChange={change} onApi={setApi} />}
        </div>
      ) : reader ? (
        <PdfView pdf={reader} onHome={home} onSave={() => copyPdf(reader)} onEdit={() => editPdf(reader)} />
      ) : (
        <Home create={create} open={open} openRecent={openRecent} draft={draft} restore={() => restore(draft!)} discard={() => { clearDraft(); setDraft(null); }} />
      )}
      {printing && cur && <PrintView data={cur.project.data} />}
      {busy && <div className="veil"><div className="busy" role="status">{busy}…</div></div>}
      {toast && <div className="toast" role="status">{toast}</div>}
      <ChartAsker />
      <Dialogs />
      <FontsDialog />
      <Asker />
    </>
  );
}
/** Which sheet "CSV (this sheet)" means; SheetEditor keeps it current. */
export const sheetIndex = { current: 0 };

function Home({ create, open, openRecent, draft, restore, discard }: { create: (k: Kind) => void; open: () => void; openRecent: (ref: string, name: string) => void; draft: Draft | null; restore: () => void; discard: () => void }) {
  const [list, setList] = useState(recents);
  const [version, setVersion] = useState<string | null>(null);
  useEffect(() => { host.version?.().then(setVersion, () => {}); }, []);
  return (
    <main className="home">
      <h1>Lonewalker Office</h1>
      {draft && (
        <div className="draft">
          <span>“{draft.name ?? draft.project?.name}” wasn't saved last time.</span>
          <button type="button" className="big primary" onClick={restore}>Restore</button>
          <button type="button" className="big" onClick={discard}>Discard</button>
        </div>
      )}
      <div className="tiles">
        {(Object.keys(KINDS) as Kind[]).map((k) => { const I = KINDS[k].icon; return <button key={k} type="button" className={`tile kind-${k}`} onClick={() => create(k)}><I size={30} strokeWidth={1.6} /><b>{KINDS[k].name}</b></button>; })}
      </div>
      <button type="button" className="big open" onClick={open}><FolderOpen size={19} /> Open file</button>
      {list.length > 0 && (
        <section>
          <h2>Recent</h2>
          <ul className="recent">
            {list.map((r) => { const I = r.kind === 'pdf' ? BookOpen : KINDS[r.kind]?.icon ?? FilePlus; return (
              <li key={r.ref} className={`kind-${r.kind}`}>
                <button type="button" onClick={() => openRecent(r.ref, r.name)}><I size={19} /><span>{r.name}</span><time>{new Date(r.at).toLocaleDateString()}</time></button>
                <Btn icon={X} label={`Remove ${r.name} from this list`} onClick={() => { dropRecent(r.ref); setList(recents()); }} />
              </li>
            ); })}
          </ul>
        </section>
      )}
      {version && <p className="version">v{version}</p>}
    </main>
  );
}
