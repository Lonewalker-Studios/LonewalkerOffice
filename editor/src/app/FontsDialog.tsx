import { Check, Download, FileUp, Plus, Trash2 } from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import { addFonts, download, listFonts, loadSource, parseFont, removeFont, saveSource, SOURCES, template, useFonts, type Listed, type Source } from './fonts';
import { host } from './host';
import { Btn, FONTS, Item, Pop } from './ui';

let show: (() => void) | null = null;
export const manageFonts = () => show?.();

/** The font menu of all three editors. */
export function FontPop({ value, base, onPick }: { value: string; base?: string; onPick: (f: string) => void }) {
  const mine = useFonts();
  const item = (f: string, close: () => void) => <Item key={f} on={f === value} style={{ fontFamily: `"${f}"` }} onClick={() => { onPick(f); close(); }}>{f}</Item>;
  return (
    <Pop label="Font" text={value} className="wide font">
      {(close) => (
        <>
          <Item icon={Plus} onClick={() => { close(); manageFonts(); }}>Add fonts</Item>
          {mine.length > 0 && <><h3>Your fonts</h3>{mine.map((f) => item(f, close))}<h3>Standard</h3></>}
          {[...new Set([...(base ? [base] : []), ...FONTS])].filter((f) => !mine.includes(f)).map((f) => item(f, close))}
        </>
      )}
    </Pop>
  );
}

const pickFiles = () => new Promise<File[]>((ok) => {
  const i = document.createElement('input');
  i.type = 'file'; i.multiple = true;
  // Phones don't know font files by their ending and would grey them out.
  if (host.kind !== 'mobile') i.accept = '.ttf,.otf,.woff,.woff2';
  i.oncancel = () => ok([]);
  i.onchange = () => ok([...(i.files ?? [])]);
  i.click();
});
const why = (e: unknown) => (e instanceof Error ? e.message : String(e)).replace(/^Error invoking remote method '[^']+': (Error: )?/, '');

export function FontsDialog() {
  const [open, setOpen] = useState(false);
  show = () => setOpen(true);
  return open ? <Dialog close={() => setOpen(false)} /> : null;
}
function Dialog({ close }: { close: () => void }) {
  const mine = useFonts(), [source, set] = useState<Source>(loadSource), [list, setList] = useState<Listed[] | null>(null), [query, setQuery] = useState(''), [busy, setBusy] = useState(''), [note, setNote] = useState<{ bad?: boolean; text: string } | null>(null);
  const setSource = (s: Source) => { set(s); saveSource(s); setNote(null); };
  useEffect(() => {
    if (source.id === 'own' || !host.get) return;
    let dead = false;
    setList(null);
    listFonts(source.id, host.get).then((l) => { if (!dead) setList(l); }, () => { if (!dead) { setList([]); setNote({ bad: true, text: `The list from ${SOURCES[source.id as 'google'].name} couldn't be loaded. Check your connection, or type a font's exact name.` }); } });
    return () => { dead = true; };
  }, [source.id]);
  const found = useMemo(() => { const q = query.trim().toLowerCase(); return (list ?? []).filter((f) => f.name.toLowerCase().includes(q)).sort((a, b) => +b.name.toLowerCase().startsWith(q) - +a.name.toLowerCase().startsWith(q)).slice(0, 60); }, [list, query]);
  const run = async (label: string, f: () => Promise<string[]>) => {
    setBusy(label); setNote(null);
    try { const got = await f(); if (got.length) setNote({ text: `Added ${got.join(', ')}.` }); } catch (e) { setNote({ bad: true, text: why(e) }); } finally { setBusy(''); }
  };
  const files = async () => { const fs = await pickFiles(); if (fs.length) await run('files', async () => addFonts(await Promise.all(fs.map(async (f) => parseFont(new Uint8Array(await f.arrayBuffer()), f.name))))); };
  const web = (name: string) => run(name || 'web', async () => {
    try { return await addFonts(await download(source, name, host.get!)); } catch (e) { throw /\b40[04]\b/.test(why(e)) ? new Error(name ? `“${name}” wasn't found at this source.` : 'Nothing was found at this address.') : e; }
  });
  let named = true, where = '';
  try { const t = template(source); named = t.includes('{name}'); where = new URL(t.replaceAll('{name}', '')).host; } catch { /* still being typed */ }
  const own = source.id === 'own';
  return (
    <div className="veil" onPointerDown={(e) => e.target === e.currentTarget && !busy && close()} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape' && !busy) close(); }}>
      <div className="dialog fonts-dialog" role="dialog" aria-modal="true" aria-label="Fonts">
        <h2>Fonts</h2>
        <button type="button" className="big" autoFocus disabled={!!busy} onClick={files}><FileUp size={17} /> Add font files</button>
        {mine.length > 0 && <ul className="font-list mine">{mine.map((f) => <li key={f}><span style={{ fontFamily: `"${f}"` }}>{f}</span><Btn icon={Trash2} label={`Remove ${f}`} disabled={!!busy} onClick={() => removeFont(f)} /></li>)}</ul>}
        {host.get && (
          <>
            <h3>From the web</h3>
            <div className="chips">{([['google', 'Google Fonts'], ['bunny', 'Bunny Fonts'], ['own', 'My own source']] as const).map(([k, n]) => <button key={k} type="button" className={source.id === k ? 'on' : ''} aria-pressed={source.id === k} disabled={!!busy} onClick={() => setSource({ ...source, id: k })}>{n}</button>)}</div>
            {own && (
              <>
                <input type="url" aria-label="Address of the source" placeholder="https://fonts.example.com" autoCapitalize="none" spellCheck={false} value={source.url} onChange={(e) => setSource({ ...source, url: e.target.value })} />
                <small>A server that works like Google Fonts, a full address with {'{name}'} where the font's name goes, or a link to one font or stylesheet.</small>
              </>
            )}
            <form className="font-find" onSubmit={(e) => { e.preventDefault(); if (!busy && (own ? where && (!named || query.trim()) : query.trim())) web(own && !named ? '' : (!own && found.find((f) => f.name.toLowerCase() === query.trim().toLowerCase())?.name) || query.trim()); }}>
              {named && <input type="search" aria-label="Font name" placeholder={own ? 'Font name' : 'Search fonts'} value={query} onChange={(e) => setQuery(e.target.value)} />}
              {(own || (list && query.trim() && !found.length)) && <button type="submit" className="big primary" disabled={!!busy || !where || (named && !query.trim())}><Download size={16} /> {busy ? 'Getting…' : 'Get'}</button>}
            </form>
            {!own && (list ? (
              <ul className="font-list">{found.map((f) => { const have = mine.includes(f.name); return <li key={f.name}><button type="button" disabled={!!busy || have} onClick={() => web(f.name)}><span>{f.name}</span><small>{busy === f.name ? 'Getting…' : f.kind}</small>{have ? <Check size={17} aria-label="Added" /> : <Download size={17} aria-hidden />}</button></li>; })}</ul>
            ) : <p className="font-wait" role="status">Loading the list…</p>)}
            {where && <small>Downloads come from {where}.</small>}
          </>
        )}
        {note && <p className={`font-note ${note.bad ? 'bad' : ''}`} role="status">{note.text}</p>}
        <div className="dialog-buttons"><button type="button" className="big primary" disabled={!!busy} onClick={close}>Done</button></div>
      </div>
    </div>
  );
}
