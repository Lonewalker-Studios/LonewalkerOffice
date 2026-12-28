import { Trash2 } from 'lucide-react';
import { useState } from 'react';
import { Btn, dialog, Field, Pick } from '../app/ui';
import type { Cond, CellStyle, Merge, Valid } from '../types';
import { colName } from './formula';
import { operand, operandText, OPS, rangeText } from './rules';

const Buttons = ({ onCancel, ok, disabled }: { onCancel: () => void; ok: string; disabled?: boolean }) => <div className="dialog-buttons"><button type="button" className="big" onClick={onCancel}>Cancel</button><button type="submit" className="big primary" disabled={disabled}>{ok}</button></div>;
const form = (go: () => void) => (e: React.FormEvent) => { e.preventDefault(); go(); };

const LOOKS: [string, CellStyle][] = [['Red', { bg: '#ffc7ce', color: '#9c0006' }], ['Yellow', { bg: '#ffeb9c', color: '#9c5700' }], ['Green', { bg: '#c6efce', color: '#006100' }], ['Blue', { bg: '#bdd7ee', color: '#1f3a5f' }], ['Bold', { b: true }]];
const SCALES: string[][] = [['#f8696b', '#ffeb84', '#63be7b'], ['#63be7b', '#ffeb84', '#f8696b'], ['#ffffff', '#5a8ac6'], ['#ffffff', '#f8696b']];
const KINDS: [string, string][] = [...Object.entries(OPS).map(([k, v]): [string, string] => ['cell ' + k, 'is ' + v]), ['text', 'contains the text'], ['dup', 'appears more than once'], ['top', 'is among the largest'], ['bottom', 'is among the smallest'], ['formula', 'makes this formula true'], ['scale', 'gets a colour by size'], ['bar', 'gets a bar by size']];
const describe = (k: Cond) => {
  const n = KINDS.find(([x]) => x === (k.kind === 'cell' ? 'cell ' + k.op : k.kind))![1];
  return n[0].toUpperCase() + n.slice(1) + (k.kind === 'cell' ? ` ${operandText(k.a)}${k.b != null ? ` and ${operandText(k.b)}` : ''}` : k.kind === 'text' ? ` "${k.a}"` : k.kind === 'top' || k.kind === 'bottom' ? ` ${k.a}` : k.kind === 'formula' ? ` =${k.a}` : '');
};
const Swatch = ({ k }: { k: Pick<Cond, 'style' | 'colors' | 'kind'> }) => <i className="rule-look" style={{ background: k.kind === 'scale' ? `linear-gradient(to right, ${k.colors!.join()})` : k.kind === 'bar' ? `linear-gradient(to right, ${k.colors![0]} 60%, #fff 60%)` : k.style?.bg ?? '#ffffff', color: k.style?.color ?? '#000000', fontWeight: k.style?.b ? 700 : 400, fontStyle: k.style?.i ? 'italic' : undefined }}>{k.kind === 'scale' || k.kind === 'bar' ? '' : 'Ab'}</i>;

/** Lists the sheet's colour rules and adds one for the selected cells. Resolves to the new list. */
export const askRules = (conds: Cond[], sel: Merge) => dialog<Cond[]>('Colour rules', (done) => <RulesForm conds={conds} sel={sel} done={done} />);
function RulesForm({ conds, sel, done }: { conds: Cond[]; sel: Merge; done: (v: Cond[] | null) => void }) {
  const [list, setList] = useState(conds), [kind, setKind] = useState('cell >'), [a, setA] = useState(''), [b, setB] = useState(''), [look, setLook] = useState(0);
  const k = kind.split(' ')[0] as Cond['kind'], op = kind.split(' ')[1], two = op === 'between' || op === 'outside', needs = k === 'cell' || k === 'text' || k === 'formula', count = k === 'top' || k === 'bottom';
  const ready = (!needs || !!a.trim()) && (!two || !!b.trim());
  const add = () => {
    const made: Cond = { at: [sel], kind: k, ...(k === 'scale' ? { colors: SCALES[look] ?? SCALES[0] } : k === 'bar' ? { colors: ['#638ec6'] } : { style: LOOKS[look][1] }), ...(k === 'cell' ? { op, a: operand(a), ...(two ? { b: operand(b) } : {}) } : k === 'formula' ? { a: a.trim().replace(/^=/, '') } : k === 'text' ? { a } : count ? { a: String(Math.max(1, Math.round(+a) || 10)) } : {}) };
    return [made, ...list];
  };
  return (
    <form onSubmit={form(() => done(ready ? add() : list))}>
      {list.length > 0 && <ul className="rule-list">{list.map((x, i) => <li key={i}><Swatch k={x} /><span>{describe(x)}<small>{x.at.map(rangeText).join(', ')}</small></span><Btn icon={Trash2} label="Delete rule" onClick={() => setList(list.filter((_, j) => j !== i))} /></li>)}</ul>}
      <h3>New rule for {rangeText(sel)}</h3>
      <Pick label="When a cell" value={kind} options={KINDS} onPick={(v) => { setKind(v); setLook(0); }} />
      {(needs || count) && <div className="pair"><Field label={k === 'formula' ? 'Formula for the first cell' : count ? 'How many' : two ? 'From' : k === 'text' ? 'Text' : 'Value'} value={a} placeholder={k === 'formula' ? '=A1>B1' : count ? '10' : 'A number, text or =A1'} onChange={setA} />{two && <Field label="To" value={b} onChange={setB} />}</div>}
      {k !== 'bar' && <div className="chips looks">{k === 'scale' ? SCALES.map((c, i) => <button key={i} type="button" className={i === look ? 'on' : ''} aria-label={`Colours ${i + 1}`} onClick={() => setLook(i)}><Swatch k={{ kind: 'scale', colors: c }} /></button>) : LOOKS.map(([n, s], i) => <button key={n} type="button" className={i === look ? 'on' : ''} aria-label={n} onClick={() => setLook(i)}><Swatch k={{ kind: 'cell', style: s }} /></button>)}</div>}
      <div className="dialog-buttons"><button type="button" className="big" onClick={() => done(null)}>Cancel</button>{list !== conds && <button type="button" className="big" onClick={() => done(list)}>Save without adding</button>}<button type="submit" className="big primary" disabled={!ready}>Add rule</button></div>
    </form>
  );
}

/** A dropdown or limit for the selected cells. Resolves to "none" to take it off. */
export const askLimit = (now: Valid | undefined, sel: Merge) => dialog<Valid | 'none'>('Limit what can be typed', (done) => <LimitForm now={now} sel={sel} done={done} />);
function LimitForm({ now, sel, done }: { now?: Valid; sel: Merge; done: (v: Valid | 'none' | null) => void }) {
  const [kind, setKind] = useState<string>(now?.kind ?? 'list'), [op, setOp] = useState(now && now.kind !== 'list' ? now.op : 'between'), [a, setA] = useState(now ? (now.kind === 'list' && now.a[0] !== '"' ? '=' + now.a : operandText(now.a)) : ''), [b, setB] = useState(operandText(now?.b)), [message, setMessage] = useState(now?.message ?? '');
  const list = kind === 'list', two = !list && (op === 'between' || op === 'outside');
  const go = () => done(kind === 'none' ? 'none' : { at: [sel], kind: kind as Valid['kind'], op: list ? '=' : op, a: list ? (a.trim()[0] === '=' ? a.trim().slice(1) : `"${a.split(/[,\n]/).map((x) => x.trim()).filter(Boolean).join(',').replace(/"/g, '""')}"`) : operand(a), ...(two ? { b: operand(b) } : {}), ...(message.trim() ? { message: message.trim() } : {}) });
  return (
    <form onSubmit={form(go)}>
      <Pick label={`Allow in ${rangeText(sel)}`} value={kind} options={[['list', 'Items from a list (dropdown)'], ['whole', 'Whole numbers'], ['decimal', 'Numbers'], ['date', 'Dates'], ['length', 'Text of a certain length'], ['none', 'Anything']]} onPick={setKind} />
      {list && <Field label="Items, separated by commas, or a range" value={a} placeholder="Yes, No, Maybe  or  =$A$1:$A$9" onChange={setA} />}
      {!list && kind !== 'none' && <><Pick label="Condition" value={op} options={Object.entries(OPS)} onPick={setOp} /><div className="pair"><Field label={two ? 'From' : 'Value'} value={a} placeholder={kind === 'date' ? '2026-12-31' : ''} onChange={setA} />{two && <Field label="To" value={b} onChange={setB} />}</div></>}
      {kind !== 'none' && <Field label="Message when something else is typed (optional)" value={message} onChange={setMessage} />}
      <Buttons onCancel={() => done(null)} ok="Save" disabled={kind !== 'none' && (!a.trim() || (two && !b.trim()))} />
    </form>
  );
}

export interface PivotAsk { by: number; across: number | null; of: number; fn: 'SUM' | 'COUNT' | 'AVERAGE' | 'MIN' | 'MAX' }
export const askPivot = (sel: Merge, heads: string[], numeric: boolean[]) => dialog<PivotAsk>('Summary table', (done) => <PivotForm sel={sel} heads={heads} numeric={numeric} done={done} />);
function PivotForm({ sel, heads, numeric, done }: { sel: Merge; heads: string[]; numeric: boolean[]; done: (v: PivotAsk | null) => void }) {
  const cols = heads.map((h, i): [string, string] => [String(sel.c1 + i), h || 'Column ' + colName(sel.c1 + i)]), n = numeric.lastIndexOf(true), g = numeric.indexOf(false);
  const [by, setBy] = useState(String(sel.c1 + Math.max(0, g))), [across, setAcross] = useState(''), [of, setOf] = useState(String(sel.c1 + (n < 0 ? 0 : n))), [fn, setFn] = useState<string>(n < 0 ? 'COUNT' : 'SUM');
  return (
    <form onSubmit={form(() => done({ by: +by, across: across === '' ? null : +across, of: +of, fn: fn as PivotAsk['fn'] }))}>
      <Pick label="One row for each" value={by} options={cols} onPick={setBy} />
      <Pick label="One column for each" value={across} options={[['', 'Nothing'], ...cols.filter(([c]) => c !== by)]} onPick={setAcross} />
      <div className="pair"><Pick label="Show the" value={fn} options={[['SUM', 'Sum'], ['COUNT', 'Count'], ['AVERAGE', 'Average'], ['MIN', 'Smallest'], ['MAX', 'Largest']]} onPick={setFn} /><Pick label="of" value={of} options={cols} onPick={setOf} /></div>
      <p className="dialog-body">It goes on a new sheet and follows the numbers when they change.</p>
      <Buttons onCancel={() => done(null)} ok="Make table" disabled={across === by} />
    </form>
  );
}

/** Names for cells. Resolves to the new set of names. */
export const askNames = (names: Record<string, string>, here: string, bad: (n: string) => boolean) => dialog<Record<string, string>>('Named cells', (done) => <NamesForm names={names} here={here} bad={bad} done={done} />);
function NamesForm({ names, here, bad, done }: { names: Record<string, string>; here: string; bad: (n: string) => boolean; done: (v: Record<string, string> | null) => void }) {
  const [list, setList] = useState(names), [name, setName] = useState('');
  const wrong = !!name.trim() && bad(name.trim());
  return (
    <form onSubmit={form(() => done(name.trim() ? { ...list, [name.trim()]: here } : list))}>
      {Object.keys(list).length > 0 && <ul className="rule-list">{Object.entries(list).map(([k, v]) => <li key={k}><span>{k}<small>{v.replace(/\$/g, '')}</small></span><Btn icon={Trash2} label={`Delete ${k}`} onClick={() => { const { [k]: _x, ...rest } = list; setList(rest); }} /></li>)}</ul>}
      <Field label={`Name for ${here.replace(/\$/g, '')}`} value={name} placeholder="Prices" onChange={setName} />
      <p className="dialog-body">{wrong ? 'Use letters, numbers and _ and start with a letter. It can’t look like a cell.' : 'Use the name in formulas, such as =SUM(Prices).'}</p>
      <Buttons onCancel={() => done(null)} ok="Save" disabled={wrong} />
    </form>
  );
}
