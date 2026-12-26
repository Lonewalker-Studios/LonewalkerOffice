import { ChartColumn, ChartPie, Plus, X } from 'lucide-react';
import { useMemo, useState } from 'react';
import { Btn, Item, Pop } from '../app/ui';
import { parseTsv } from '../sheet/ops';
import type { Chart, ChartType } from '../types';
import { canStack, CHART_TYPES, fromGrid, isPie, toGrid } from './model';
import { chartSvg } from './svg';

/** Set for charts whose numbers live in cells: a typed range, and how to build a chart from it. */
export interface FromCells { range: string; build: (type: ChartType, range: string) => Chart | null }
interface Request { chart: Chart; title: string; cells?: FromCells; done: (c: Chart | null) => void }
let show: ((r: Request) => void) | null = null;
/** Let the user change a chart. Resolves to the new chart, or null if they cancel. */
export const editChart = (chart: Chart, title = 'Edit chart', cells?: FromCells) => new Promise<Chart | null>((done) => show?.({ chart, title, cells, done }));

export function ChartAsker() {
  const [r, set] = useState<(Request & { key: number }) | null>(null);
  show = (x) => set((old) => ({ ...x, key: (old?.key ?? 0) + 1 }));
  return r && <Dialog key={r.key} r={r} end={(c) => { set(null); r.done(c); }} />;
}
/** Toolbar button listing the kinds of chart. */
export const ChartPop = ({ onPick }: { onPick: (t: ChartType) => void }) => (
  <Pop icon={ChartColumn} label="Add chart">{(close) => CHART_TYPES.map(([t, n]) => <Item key={t} onClick={() => { close(); onPick(t); }}>{n}</Item>)}</Pop>
);
export const EditChartBtn = ({ onClick }: { onClick: () => void }) => <Btn icon={ChartPie} label="Edit chart" text className="on" onClick={onClick} />;

const num = (s: string) => { const t = s.trim().replace(/,(?=\d{3}(\D|$))/g, ''); const k = /%$/.test(t) ? 100 : 1, n = t ? Number(t.replace(/^[$€£¥]|%$/g, '')) : NaN; return Number.isFinite(n) ? n / k : null; };
const group = (t: ChartType) => (t === 'scatter' ? 'xy' : isPie(t) ? 'pie' : 'plain');

function Dialog({ r, end }: { r: Request; end: (c: Chart | null) => void }) {
  const [type, setType] = useState(r.chart.type), [title, setTitle] = useState(r.chart.title), [stacked, setStacked] = useState(r.chart.stacked);
  const [grid, setGrid] = useState(() => toGrid(r.chart).map((row) => row.map((v) => (v == null ? '' : String(v)))));
  const [range, setRange] = useState(r.cells?.range ?? '');
  const chart = useMemo((): Chart | null => {
    const { stacked: _s, ...old } = r.chart, look = { type, title: title.trim(), ...(stacked && canStack(type) ? { stacked } : {}) };
    if (r.cells) {
      // Only work the data out again when it has to change, so charts from other programs keep theirs.
      if (range.trim() === r.cells.range && group(type) === group(r.chart.type)) return { ...old, ...look };
      const c = r.cells.build(type, range);
      return c && { ...old, ...c, ...look, series: c.series.map((s, i) => ({ ...s, ...(r.chart.series[i]?.color ? { color: r.chart.series[i].color } : {}) })) };
    }
    const g = [...grid];
    while (g.length > 2 && g[g.length - 1].every((x) => !x.trim())) g.pop();
    return { ...fromGrid({ ...old, type }, g.map((row, y) => row.map((v, x) => (!y ? v : !x ? (type === 'scatter' ? num(v) ?? y : v) : num(v))))), ...look };
  }, [type, title, stacked, grid, range]);
  const width = grid[0].length;
  const put = (y: number, x: number, v: string) => setGrid(grid.map((row, i) => (i === y ? row.map((c, k) => (k === x ? v : c)) : row)));
  const paste = (e: React.ClipboardEvent, y: number, x: number) => {
    const t = parseTsv(e.clipboardData.getData('text/plain').replace(/\r\n?/g, '\n')).slice(0, 500).map((q) => q.slice(0, 30));
    if (t.length < 2 && t[0].length < 2) return;
    e.preventDefault();
    const rows = Math.max(grid.length, y + t.length), cols = Math.max(width, x + Math.max(...t.map((q) => q.length)));
    setGrid(Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, k) => t[i - y]?.[k - x] ?? grid[i]?.[k] ?? '')));
  };
  const only = isPie(type) ? 2 : width; // a pie shows one set of numbers
  return (
    <div className="veil" onPointerDown={(e) => e.target === e.currentTarget && end(null)} onKeyDown={(e) => { e.stopPropagation(); if (e.key === 'Escape') end(null); }}>
      <form className="dialog chart-dialog" role="dialog" aria-modal="true" aria-label={r.title} onSubmit={(e) => { e.preventDefault(); if (chart) end(chart); }}>
        <h2>{r.title}</h2>
        <div className="chips">{CHART_TYPES.map(([t, n]) => <button key={t} type="button" aria-pressed={t === type} className={t === type ? 'on' : ''} onClick={() => setType(t)}>{n}</button>)}</div>
        {canStack(type) && <div className="chips">{([[undefined, 'Side by side'], ['stack', 'Stacked'], ['percent', 'Out of 100%']] as const).map(([s, n]) => <button key={n} type="button" aria-pressed={s === stacked} className={s === stacked ? 'on' : ''} onClick={() => setStacked(s)}>{type === 'area' && !s ? 'Overlapping' : n}</button>)}</div>}
        {chart ? <div className="chart-preview" dangerouslySetInnerHTML={{ __html: chartSvg({ ...chart, size: 9 }, 440, 210) }} /> : <div className="chart-preview none">There are no numbers in those cells.</div>}
        <input aria-label="Chart title" placeholder="Title (optional)" autoFocus value={title} onChange={(e) => setTitle(e.target.value)} />
        {r.cells ? (
          <label className="chart-range">Cells to show<input value={range} autoCapitalize="characters" spellCheck={false} onChange={(e) => setRange(e.target.value)} /></label>
        ) : (
          <div className="chart-grid">
            <table>
              <tbody>
                {grid.map((row, y) => (
                  <tr key={y}>
                    {row.map((v, x) => (
                      <td key={x} className={x >= only ? 'off' : ''}>{!y && !x ? null : <input aria-label={!y ? `Name of series ${x}` : !x ? `Label ${y}` : `${grid[0][x] || 'Series ' + x}, ${grid[y][0] || 'row ' + y}`} className={y && x ? 'num' : ''} inputMode={y && x ? 'decimal' : undefined} value={v} onChange={(e) => put(y, x, e.target.value)} onPaste={(e) => paste(e, y, x)} />}</td>
                    ))}
                    <td>{y > 0 && grid.length > 2 && <button type="button" className="x" aria-label={`Remove row ${y}`} onClick={() => setGrid(grid.filter((_, i) => i !== y))}><X size={14} /></button>}</td>
                  </tr>
                ))}
                {width > 2 && <tr>{grid[0].map((_, x) => <td key={x}>{x > 0 && <button type="button" className="x" aria-label={`Remove series ${x}`} onClick={() => setGrid(grid.map((row) => row.filter((_, k) => k !== x)))}><X size={14} /></button>}</td>)}<td /></tr>}
              </tbody>
            </table>
            <div className="row">
              <Btn icon={Plus} label="Row" text onClick={() => setGrid([...grid, grid[0].map(() => '')])} />
              {!isPie(type) && <Btn icon={Plus} label="Series" text onClick={() => setGrid(grid.map((row, y) => [...row, y ? '' : `Series ${width}`]))} />}
            </div>
          </div>
        )}
        <div className="dialog-buttons"><button type="button" className="big" onClick={() => end(null)}>Cancel</button><button type="submit" className="big primary" disabled={!chart}>Done</button></div>
      </form>
    </div>
  );
}
