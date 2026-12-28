import { memo } from 'react';
import { chartSvg } from '../chart/svg';
import { toHtml } from '../formats/rich';
import type { Slide, SlideEl } from '../types';

const PATH: Record<string, string> = { triangle: 'M50 0L100 100L0 100Z', diamond: 'M50 0L100 50L50 100L0 50Z', rightArrow: 'M0 25L50 25L50 0L100 50L50 100L50 75L0 75Z' };

export const place = (e: SlideEl): React.CSSProperties => ({ left: e.x, top: e.y, width: e.w, height: e.h, transform: e.rot ? `rotate(${e.rot}deg)` : undefined });
export const textCss = (e: SlideEl): React.CSSProperties => ({ justifyContent: { top: 'flex-start', middle: 'center', bottom: 'flex-end' }[e.anchor ?? 'top'], padding: (e.inset ?? [10, 5, 10, 5]).map((_, i, a) => a[[1, 2, 3, 0][i]] + 'px').join(' ') });
const gid = (e: SlideEl) => 'g' + e.id.replace(/\W/g, '');
/** CSS gradient -> SVG gradient, so it follows the outline of any shape. */
function grad(e: SlideEl) {
  const st = [...e.fill!.matchAll(/(#[0-9a-f]{6,8})(?: ([\d.]+)%)?/gi)], a = ((+(/([\d.]+)deg/.exec(e.fill!)?.[1] ?? 180) - 90) * Math.PI) / 180;
  const stops = st.map((s, i) => <stop key={i} offset={`${s[2] ?? (i / Math.max(1, st.length - 1)) * 100}%`} stopColor={s[1]} />);
  return e.fill!.startsWith('radial') ? <radialGradient id={gid(e)}>{stops}</radialGradient> : <linearGradient id={gid(e)} x1={0.5 - Math.cos(a) / 2} y1={0.5 - Math.sin(a) / 2} x2={0.5 + Math.cos(a) / 2} y2={0.5 + Math.sin(a) / 2}>{stops}</linearGradient>;
}

export function Body({ e, text = true }: { e: SlideEl; text?: boolean }) {
  const flip = e.flipH || e.flipV ? `scale(${e.flipH ? -1 : 1}, ${e.flipV ? -1 : 1})` : undefined;
  if (e.type === 'image') return <img src={e.src} alt="" draggable={false} style={{ transform: flip }} />;
  if (e.type === 'chart') return <div className="chart-fill" dangerouslySetInnerHTML={{ __html: chartSvg(e.chart!, e.w, e.h) }} />;
  if (e.type === 'raw') return <div className="raw-box">{e.label}</div>;
  if (e.type === 'table') return text ? <div className="rich slide-text table" dangerouslySetInnerHTML={{ __html: toHtml(e.doc!) }} /> : null;
  const k = e.shape ?? 'rect', sw = e.stroke ? e.strokeW ?? 1 : 0, box = (k === 'rect' || k === 'roundRect' || k === 'ellipse');
  const pic = e.fill?.startsWith('url('), g = e.fill?.includes('gradient');
  const paint = { fill: k === 'line' || !e.fill || pic ? 'none' : g ? `url(#${gid(e)})` : e.fill, stroke: e.stroke ?? 'none', strokeWidth: sw, vectorEffect: 'non-scaling-stroke' as const };
  return (
    <>
      {pic && <div className="fillpic" style={{ background: e.fill, borderRadius: k === 'ellipse' ? '50%' : undefined }} />}
      {(e.fill || e.stroke) && (
        <svg className="shape" viewBox={box ? undefined : '0 0 100 100'} preserveAspectRatio="none" style={{ transform: flip }} aria-hidden="true">
          {g && <defs>{grad(e)}</defs>}
          {k === 'ellipse' ? <ellipse cx="50%" cy="50%" rx={Math.max(0, e.w / 2)} ry={Math.max(0, e.h / 2)} {...paint} />
            : box ? <rect width="100%" height="100%" rx={k === 'roundRect' ? Math.min(e.w, e.h) * 0.167 : 0} {...paint} />
              : <path d={k === 'line' ? 'M0 0L100 100' : k === 'path' ? e.path : PATH[k]} {...paint} />}
        </svg>
      )}
      {text && k !== 'line' && <div className="rich slide-text" style={textCss(e)} dangerouslySetInnerHTML={{ __html: toHtml(e.doc ?? { type: 'doc' }) }} />}
    </>
  );
}
/** A slide drawn at full size and scaled down with CSS. */
export const SlideView = memo(function SlideView({ slide, w, h, scale, n = 1 }: { slide: Slide; n?: number; w: number; h: number; scale: number }) {
  return (
    <div className="slide-frame" style={{ width: w * scale, height: h * scale }}>
      <div className="slide" style={{ width: w, height: h, background: slide.bg, counterReset: `slide ${n}`, transform: `scale(${scale})` }}>
        {[...(slide.decor ?? []), ...slide.els].map((e) => <div key={e.id} className="el" style={place(e)}><Body e={e} /></div>)}
      </div>
    </div>
  );
});
