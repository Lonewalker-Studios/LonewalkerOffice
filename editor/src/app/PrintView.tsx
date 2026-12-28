import { resolveChart } from '../chart/model';
import { chartSvg } from '../chart/svg';
import { docHtml, marginCss } from '../formats/docparts';
import { fontStack } from '../formats/rich';
import { Calc, format } from '../sheet/formula';
import { DEF_H, DEF_W, used } from '../sheet/ops';
import { barCss, cellCss } from '../sheet/SheetEditor';
import { filteredOut, Rules } from '../sheet/rules';
import { SlideView } from '../slides/SlideView';
import type { Data, SheetData } from '../types';
import { sheetIndex } from './App';

/** Paper version of the open file; the print stylesheet hides everything else. `data-paper` is the size and margins in points, for phones. */
export function PrintView({ data: d }: { data: Data }) {
  if (d.kind === 'doc') {
    const p = d.page, D = d.defaults;
    return (
      <div className="print" data-paper={[p.width, p.height, p.top, p.right, p.bottom, p.left].join(' ')}>
        <style>{`@page{size:${p.width}pt ${p.height}pt;margin:${p.top}pt ${p.right}pt ${p.bottom}pt ${p.left}pt;${marginCss(d.header, d.footer, fontStack(D.font))}}`}</style>
        <div className="rich" style={{ '--font': fontStack(D.font), '--size': D.size + 'pt', '--after': D.after + 'pt', '--line': D.line, '--ink': D.color } as React.CSSProperties} dangerouslySetInnerHTML={{ __html: docHtml(d.body) }} />
      </div>
    );
  }
  if (d.kind === 'slides') return <div className="print" data-paper={[d.w * 0.75, d.h * 0.75, 0, 0, 0, 0].join(' ')}><style>{`@page{size:${d.w}px ${d.h}px;margin:0}`}</style>{d.slides.map((s, i) => <div key={s.id} className="print-slide"><SlideView slide={s} n={i + 1} w={d.w} h={d.h} scale={1} /></div>)}</div>;
  return <PrintSheet d={d} si={sheetIndex.current} />;
}
function PrintSheet({ d, si }: { d: SheetData; si: number }) {
  const s = d.sheets[si] ?? d.sheets[0], u = used(s), calc = new Calc(d), at = d.sheets.indexOf(s), out = filteredOut(d, calc, at), rules = new Rules(d, calc, at), charts = (s.charts ?? []).filter((c) => c.chart);
  // Make room for charts that reach past the filled cells.
  const reach = (last: number, sizes: Record<number, number>, def: number, px: number) => { let i = 0, p = 0; while (i <= last || (p < px && i < 5000)) p += sizes[i++] ?? def; return i; };
  const rows = reach(u.r, s.rowH, DEF_H, Math.max(0, ...charts.map((c) => c.y + c.h))), w = Array.from({ length: reach(u.c, s.colW, DEF_W, Math.max(0, ...charts.map((c) => c.x + c.w))) }, (_, c) => s.colW[c] ?? DEF_W), total = w.reduce((a, b) => a + b, 0);
  const skip = new Set(s.merges.flatMap((m) => Array.from({ length: (m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) - 1 }, (_, i) => { const k = i + 1, n = m.c2 - m.c1 + 1; return `${m.r1 + Math.floor(k / n)},${m.c1 + (k % n)}`; })));
  // Landscape for wide sheets, then shrink to one page across.
  const land = total > 720, fit = Math.min(1, (land ? 1031 : 702) / total);
  return (
    <div className="print" data-paper={`${land ? '842 595' : '595 842'} 34 34 34 34`}>
      <style>{`@page{size:A4 ${land ? 'landscape' : 'portrait'};margin:12mm}`}</style>
      <div className="print-area" style={{ width: total, zoom: fit }}>
      <table className="print-sheet" style={{ width: total }}>
        <colgroup>{w.map((x, i) => <col key={i} style={{ width: x }} />)}</colgroup>
        <tbody>
          {Array.from({ length: rows }, (_, r) => s.rowH[r] !== 0 && !out.has(r) && (
            <tr key={r} style={{ height: s.rowH[r] ?? 21 }}>
              {w.map((_, c) => {
                if (skip.has(`${r},${c}`)) return null;
                const x = s.rows[r]?.[c], m = s.merges.find((q) => q.r1 === r && q.c1 === c), v = x ? (x.f != null ? calc.get(at, r, c) : x.v) : null, rule = s.conds && rules.look(r, c), st = rule?.style ? { ...d.styles[x?.s ?? 0], ...rule.style } : d.styles[x?.s ?? 0], t = format(v, st?.nf);
                const { justifyContent, alignItems, ...css } = cellCss(st, v, t.color);
                return <td key={c} colSpan={m ? m.c2 - m.c1 + 1 : 1} rowSpan={m ? m.r2 - m.r1 + 1 : 1} style={{ ...css, ...(rule?.bar ? barCss(rule.bar) : {}), textAlign: justifyContent === 'flex-end' ? 'right' : justifyContent === 'center' ? 'center' : 'left', verticalAlign: alignItems === 'center' ? 'middle' : alignItems === 'flex-start' ? 'top' : 'bottom' }}>{t.text}</td>;
              })}
            </tr>
          ))}
        </tbody>
      </table>
      {charts.map((c) => <div key={c.id} className="print-chart" style={{ left: c.x, top: c.y }} dangerouslySetInnerHTML={{ __html: chartSvg(resolveChart(c.chart!, d, calc), c.w, c.h) }} />)}
      </div>
    </div>
  );
}
