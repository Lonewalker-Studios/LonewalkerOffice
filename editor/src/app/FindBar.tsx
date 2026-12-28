import { ArrowDown, ArrowUp, CaseSensitive, X } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import { Btn } from './ui';

/** What each editor does for the bar. Positions count from 0; -1 means nothing is found. */
export interface Finder { count: number; at: number; find: (text: string, exact: boolean) => void; step: (d: 1 | -1) => void; replace: (by: string) => void; replaceAll: (by: string) => void }
export const matcher = (text: string, exact: boolean, whole = false) => new RegExp((whole ? '^' : '') + text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + (whole ? '$' : ''), exact ? 'gu' : 'giu');

export function FindBar({ f, onClose }: { f: Finder; onClose: () => void }) {
  const [text, setText] = useState(''), [by, setBy] = useState(''), [exact, setExact] = useState(false);
  const box = useRef<HTMLInputElement>(null);
  useEffect(() => { box.current?.focus(); return () => f.find('', false); }, []);
  useEffect(() => { f.find(text, exact); }, [text, exact]);
  return (
    <div className="findbar" role="search" onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') onClose(); }}>
      <input ref={box} aria-label="Find" placeholder="Find" value={text} onChange={(e) => setText(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); f.step(e.shiftKey ? -1 : 1); } }} />
      <Btn icon={CaseSensitive} label="Match capitals" on={exact} onClick={() => setExact(!exact)} />
      <small aria-live="polite">{text ? (f.count ? `${f.at + 1} of ${f.count}` : 'Not found') : ''}</small>
      <Btn icon={ArrowUp} label="Previous" disabled={!f.count} onClick={() => f.step(-1)} />
      <Btn icon={ArrowDown} label="Next" disabled={!f.count} onClick={() => f.step(1)} />
      <span className="find-by">
        <input aria-label="Replace with" placeholder="Replace with" value={by} onChange={(e) => setBy(e.target.value)} onKeyDown={(e) => { if (e.key === 'Enter') { e.preventDefault(); if (f.count) f.replace(by); } }} />
        <button type="button" className="big" disabled={!f.count} onClick={() => f.replace(by)}>Replace</button>
        <button type="button" className="big" disabled={!f.count} onClick={() => f.replaceAll(by)}>All</button>
      </span>
      <Btn icon={X} label="Close" onClick={onClose} />
    </div>
  );
}
