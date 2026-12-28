import type { Editor } from '@tiptap/react';
import { useState } from 'react';
import { ask, dialog, Field } from '../app/ui';
import { blankStrip } from '../formats/docparts';
import type { Strip } from '../types';

const SYMBOLS = '© ® ™ § ¶ † ‡ • … – — ° ± × ÷ ≈ ≠ ≤ ≥ ∞ √ ∑ ∏ ∫ π Ω µ α β γ δ θ λ σ φ ½ ¼ ¾ ⅓ ⅔ ² ³ € £ ¥ ¢ ₹ ← ↑ → ↓ ↔ ⇒ ✓ ✗ ★ ☆ ☐ ☑ ♥ ♦ ♣ ♠ ♪ « » „ “ ” ‘ ’ ¿ ¡ À Á Â Ä Å Æ Ç È É Ê Ë Ñ Ö Ø Ü ß à á â ä å æ ç è é ê ë ñ ö ø ü'.split(' ');
export const Symbols = ({ onPick }: { onPick: (c: string) => void }) => <div className="symbols">{SYMBOLS.map((c) => <button key={c} type="button" onPointerDown={(e) => e.preventDefault()} onClick={() => onPick(c)}>{c}</button>)}</div>;

/** Add a note at the cursor, or change the one at `pos`. */
export async function editNote(ed: Editor, pos?: number) {
  const old = pos == null ? undefined : ed.state.doc.nodeAt(pos);
  const a = await ask({ title: old ? 'Edit footnote' : 'Footnote', body: old ? 'Clear the text to delete the note.' : undefined, input: { value: old?.attrs.text ?? '', label: 'Note', placeholder: 'Text at the bottom of the page' }, buttons: [{ label: 'Cancel', value: '' }, { label: old ? 'Save' : 'Add', value: 'ok', primary: true }] });
  const text = a.text.trim();
  if (a.value === 'ok') {
    if (!old) { if (text) ed.chain().focus().insertContentAt(ed.state.selection.to, { type: 'footnote', attrs: { text } }).run(); }
    else if (text) ed.view.dispatch(ed.state.tr.setNodeMarkup(pos!, undefined, { ...old.attrs, text }));
    else ed.view.dispatch(ed.state.tr.delete(pos!, pos! + 1));
  }
  ed.commands.focus();
}

export interface HeadFoot { header?: Strip; footer?: Strip }
export const askHeadFoot = (now: HeadFoot, rich: boolean) => dialog<HeadFoot>('Header and footer', (done) => <Form now={now} rich={rich} done={done} />);
function Form({ now, rich, done }: { now: HeadFoot; rich: boolean; done: (v: HeadFoot | null) => void }) {
  const [h, setH] = useState<Strip>(now.header ?? ['', '', '']), [f, setF] = useState<Strip>(now.footer ?? ['', '', '']);
  const row = (v: Strip, set: (s: Strip) => void) => <div className="pair">{(['Left', 'Middle', 'Right'] as const).map((n, i) => <Field key={n} label={n} value={v[i]} onChange={(x) => set(v.map((y, k) => (k === i ? x : y)) as Strip)} />)}</div>;
  const numbered = [...h, ...f].some((x) => x.includes('{page}'));
  return (
    <form onSubmit={(e) => { e.preventDefault(); done({ header: blankStrip(h) ? undefined : h, footer: blankStrip(f) ? undefined : f }); }}>
      {rich && <p className="dialog-body">This document has pictures or several lines here. They are kept unless you change the text of that part.</p>}
      <h3>Top of every page</h3>{row(h, setH)}
      <h3>Bottom of every page</h3>{row(f, setF)}
      <p className="dialog-body">{'{page}'} becomes the page number and {'{pages}'} the number of pages.</p>
      {!numbered && <button type="button" className="big" onClick={() => setF([f[0], 'Page {page} of {pages}', f[2]])}>Add page numbers</button>}
      <div className="dialog-buttons"><button type="button" className="big" onClick={() => done(null)}>Cancel</button><button type="submit" className="big primary">Save</button></div>
    </form>
  );
}
