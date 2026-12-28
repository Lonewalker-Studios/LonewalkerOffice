import type { LucideIcon } from 'lucide-react';
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { createPortal } from 'react-dom';

/** Toolbar buttons must not steal focus, or the text selection they act on would be lost. */
export function Btn({ icon: I, label, on, disabled, onClick, text, className }: { icon?: LucideIcon; label: string; on?: boolean; disabled?: boolean; onClick: () => void; text?: boolean; className?: string }) {
  return (
    <button type="button" className={`btn ${on ? 'on' : ''} ${className ?? ''}`} title={label} aria-label={label} aria-pressed={on} disabled={disabled} onPointerDown={(e) => e.preventDefault()} onMouseDown={(e) => e.preventDefault()} onClick={onClick}>
      {I && <I size={19} strokeWidth={1.9} />}
      {text && <span>{label}</span>}
    </button>
  );
}
export const Sep = () => <span className="sep" />;

/** A button that opens a small panel. Fixed-positioned so the scrolling toolbar can't clip it. */
export function Pop({ icon: I, label, text, children, swatch, className, disabled, out }: { /** Draw the panel at the top of the page, for buttons inside scrolling areas. */ out?: boolean; icon?: LucideIcon; label: string; text?: string; swatch?: string; className?: string; disabled?: boolean; children: (close: () => void) => ReactNode }) {
  const [at, setAt] = useState<React.CSSProperties | null>(null);
  const btn = useRef<HTMLButtonElement>(null), panel = useRef<HTMLDivElement>(null);
  const toggle = () => {
    if (at) return setAt(null);
    const r = btn.current!.getBoundingClientRect(), up = r.top > innerHeight / 2;
    const right = r.left > innerWidth / 2;
    setAt({ ...(up ? { bottom: innerHeight - r.top + 6 } : { top: r.bottom + 6 }), ...(right ? { right: Math.max(8, innerWidth - r.right) } : { left: Math.max(8, r.left) }), maxHeight: (up ? r.top : innerHeight - r.bottom) - 16 });
  };
  useEffect(() => {
    if (!at) return;
    const down = (e: Event) => { if (!panel.current?.contains(e.target as Node) && !btn.current?.contains(e.target as Node)) setAt(null); };
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); setAt(null); } };
    const gone = () => setAt(null);
    document.addEventListener('pointerdown', down, true); document.addEventListener('keydown', key, true); window.addEventListener('resize', gone);
    return () => { document.removeEventListener('pointerdown', down, true); document.removeEventListener('keydown', key, true); window.removeEventListener('resize', gone); };
  }, [at]);
  return (
    <>
      <button ref={btn} type="button" className={`btn ${at ? 'on' : ''} ${className ?? ''}`} title={label} aria-label={label} aria-haspopup="true" aria-expanded={!!at} disabled={disabled} onPointerDown={(e) => e.preventDefault()} onMouseDown={(e) => e.preventDefault()} onClick={toggle}>
        {I && <I size={19} strokeWidth={1.9} />}
        {text != null && <span className="pop-text">{text}</span>}
        {swatch && <i className="swatch-bar" style={{ background: swatch }} />}
      </button>
      {at && (out ? createPortal(<div ref={panel} className="panel" style={at}>{children(() => setAt(null))}</div>, document.querySelector('.app') ?? document.body) : <div ref={panel} className="panel" style={at}>{children(() => setAt(null))}</div>)}
    </>
  );
}
export function Item({ children, onClick, on, icon: I, danger, style, disabled }: { children: ReactNode; onClick: () => void; on?: boolean; icon?: LucideIcon; danger?: boolean; style?: React.CSSProperties; disabled?: boolean }) {
  return <button type="button" className={`item ${on ? 'on' : ''} ${danger ? 'danger' : ''}`} style={style} disabled={disabled} onPointerDown={(e) => e.preventDefault()} onMouseDown={(e) => e.preventDefault()} onClick={onClick}>{I && <I size={17} />}<span>{children}</span></button>;
}

const COLORS = ['#000000', '#4a5568', '#a0aec0', '#ffffff', '#c53030', '#dd6b20', '#d69e2e', '#2f855a', '#2c7a7b', '#2b6cb0', '#553c9a', '#b83280', '#fed7d7', '#feebc8', '#fefcbf', '#c6f6d5', '#b2f5ea', '#bee3f8', '#d6bcfa', '#fed7e2'];
export function Colors({ value, none, onPick }: { value?: string; none?: string; onPick: (c: string | null) => void }) {
  return (
    <div className="colors">
      {none && <Item onClick={() => onPick(null)}>{none}</Item>}
      <div className="grid">{COLORS.map((c) => <button key={c} type="button" className={value?.toLowerCase() === c ? 'on' : ''} style={{ background: c }} aria-label={c} onPointerDown={(e) => e.preventDefault()} onClick={() => onPick(c)} />)}</div>
      <label className="item">Custom<input type="color" value={/^#[0-9a-f]{6}$/i.test(value ?? '') ? value : '#000000'} onChange={(e) => onPick(e.target.value)} /></label>
    </div>
  );
}
export const FONTS = ['Calibri', 'Arial', 'Aptos', 'Cambria', 'Consolas', 'Courier New', 'Garamond', 'Georgia', 'Helvetica', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
export const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 44, 54, 66, 80];

export const Field = ({ label, value, placeholder, onChange }: { label: string; value: string; placeholder?: string; onChange: (v: string) => void }) => <label className="field">{label}<input value={value} placeholder={placeholder} autoComplete="off" spellCheck={false} onChange={(e) => onChange(e.target.value)} /></label>;
export const Pick = ({ label, value, options, onPick }: { label: string; value: string; options: [string, string][]; onPick: (v: string) => void }) => <label className="field">{label}<select value={value} onChange={(e) => onPick(e.target.value)}>{options.map(([k, n]) => <option key={k} value={k}>{n}</option>)}</select></label>;
interface Own { title: string; body: (done: (v: any) => void) => ReactNode; done: (v: any) => void }
let open: ((d: Own) => void) | null = null;
/** A dialog with contents of its own. Resolves to null if dismissed. */
export const dialog = <T,>(title: string, body: (done: (v: T | null) => void) => ReactNode) => new Promise<T | null>((done) => open?.({ title, body, done }));
export function Dialogs() {
  const [d, set] = useState<(Own & { key: number }) | null>(null);
  open = (x) => set((old) => ({ ...x, key: (old?.key ?? 0) + 1 }));
  if (!d) return null;
  const end = (v: any) => { set(null); d.done(v); };
  return (
    <div className="veil" onPointerDown={(e) => e.target === e.currentTarget && end(null)} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') end(null); }}>
      <div key={d.key} className="dialog wide-dialog" role="dialog" aria-modal="true" aria-label={d.title}><h2>{d.title}</h2>{d.body(end)}</div>
    </div>
  );
}

export interface Ask { title: string; body?: ReactNode; buttons: { label: string; value: string; primary?: boolean; danger?: boolean }[]; input?: { value: string; placeholder?: string; label?: string; secret?: boolean } }
let show: ((a: Ask & { done: (v: string | null, text: string) => void }) => void) | null = null;
/** Modal question. Resolves to the chosen value, or null if dismissed. */
export const ask = (a: Ask) => new Promise<{ value: string | null; text: string }>((ok) => show?.({ ...a, done: (value, text) => ok({ value, text }) }));
export const tell = (title: string, body?: string) => ask({ title, body, buttons: [{ label: 'OK', value: 'ok', primary: true }] });
export function Asker() {
  const [a, set] = useState<(Ask & { done: (v: string | null, t: string) => void }) | null>(null);
  const [text, setText] = useState('');
  show = (x) => { setText(x.input?.value ?? ''); set(x); };
  if (!a) return null;
  const end = (v: string | null) => { set(null); a.done(v, text); };
  const main = a.buttons.find((b) => b.primary);
  return (
    <div className="veil" onPointerDown={(e) => e.target === e.currentTarget && end(null)} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') end(null); }}>
      <form className="dialog" role="dialog" aria-modal="true" aria-label={a.title} onSubmit={(e) => { e.preventDefault(); if (main) end(main.value); }}>
        <h2>{a.title}</h2>
        {a.body && <div className="dialog-body">{a.body}</div>}
        {a.input && <input autoFocus type={a.input.secret ? 'password' : 'text'} autoComplete="off" aria-label={a.input.label ?? a.title} value={text} placeholder={a.input.placeholder} onChange={(e) => setText(e.target.value)} onFocus={(e) => e.target.select()} />}
        <div className="dialog-buttons">{a.buttons.map((b) => <button key={b.value} type={b.primary ? 'submit' : 'button'} autoFocus={b.primary && !a.input} className={`big ${b.primary ? 'primary' : ''} ${b.danger ? 'danger' : ''}`} onClick={b.primary ? undefined : () => end(b.value)}>{b.label}</button>)}</div>
      </form>
    </div>
  );
}
