import type { Editor } from '@tiptap/react';
import { useEditorState } from '@tiptap/react';
import { useEffect, useState } from 'react';
import { AlignCenter, AlignJustify, AlignLeft, AlignRight, Baseline, Bold, Highlighter, Image as ImageIcon, Indent, Italic, Link2, List, ListOrdered, Minus, ListTree, Omega, Outdent, Paintbrush, PanelTop, Plus, Quote, SquarePlus, RemoveFormatting, SeparatorHorizontal, Strikethrough, Subscript, Superscript, Table2, Trash2, Underline } from 'lucide-react';
import { ChartPop, EditChartBtn, editChart } from '../chart/ChartDialog';
import { sampleChart } from '../chart/model';
import { cleanFont, hex, safeHref, toPt } from '../formats/rich';
import { HEADINGS } from '../types';
import { FontPop } from '../app/FontsDialog';
import { editNote, Symbols } from './insert';
import { ask, Btn, Colors, Item, Pop, Sep, SIZES } from '../app/ui';

/** Pick a picture and shrink oversized photos so files stay small. */
export function pickImage(max = 1600): Promise<{ src: string; width: number; height: number } | null> {
  return new Promise((ok) => {
    const i = document.createElement('input');
    i.type = 'file'; i.accept = 'image/png,image/jpeg,image/gif,image/webp,image/bmp,image/svg+xml';
    i.oncancel = () => ok(null);
    i.onchange = () => (i.files?.[0] ? readImage(i.files[0], max).then(ok) : ok(null));
    i.click();
  });
}
export function readImage(f: Blob, max = 1600): Promise<{ src: string; width: number; height: number } | null> {
  return new Promise((ok) => {
    const r = new FileReader();
    r.onerror = () => ok(null);
    r.onload = () => {
      const im = new Image();
      im.onerror = () => ok(null);
      im.onload = () => {
        const w = im.naturalWidth || 300, h = im.naturalHeight || 300, k = Math.min(1, max / Math.max(w, h));
        if (k === 1 && /image\/(png|jpeg|gif)/.test(f.type)) return ok({ src: r.result as string, width: w, height: h });
        const c = document.createElement('canvas');
        c.width = Math.round(w * k); c.height = Math.round(h * k);
        c.getContext('2d')!.drawImage(im, 0, 0, c.width, c.height);
        ok({ src: c.toDataURL(f.type === 'image/jpeg' ? 'image/jpeg' : 'image/png', 0.88), width: c.width, height: c.height });
      };
      im.src = r.result as string;
    };
    r.readAsDataURL(f);
  });
}
export async function editLink(ed: Editor) {
  const old = ed.getAttributes('link').href ?? '';
  const a = await ask({ title: 'Link', input: { value: old, placeholder: 'example.com' }, buttons: [...(old ? [{ label: 'Remove', value: 'x' }] : []), { label: 'Apply', value: 'ok', primary: true }] });
  if (a.value === 'x' || (a.value === 'ok' && !a.text.trim())) return void ed.chain().focus().extendMarkRange('link').unsetLink().run();
  if (a.value !== 'ok') return void ed.commands.focus();
  const t = a.text.trim(), href = safeHref(t) ?? safeHref(/^[^\s@]+@[^\s@]+$/.test(t) ? 'mailto:' + t : 'https://' + t);
  if (!href) return;
  if (ed.state.selection.empty && !old) ed.chain().focus().insertContent({ type: 'text', text: t, marks: [{ type: 'link', attrs: { href } }] }).run();
  else ed.chain().focus().extendMarkRange('link').setLink({ href }).run();
}

/** The formatting bar shared by documents and slide text. */
export default function TextTools({ ed, base, doc }: { ed: Editor; base: { font: string; size: number; color: string }; doc?: { maxWidth: number; headFoot: () => void } }) {
  const s = useEditorState({
    editor: ed,
    selector: ({ editor: e }) => {
      const st = e.getAttributes('textStyle'), level = e.isActive('heading') ? e.getAttributes('heading').level : 0;
      const block = e.getAttributes(level ? 'heading' : 'paragraph');
      return {
        level, bold: e.isActive('bold'), italic: e.isActive('italic'), underline: e.isActive('underline'), strike: e.isActive('strike'), sub: e.isActive('subscript'), sup: e.isActive('superscript'),
        bullet: e.isActive('bulletList'), number: e.isActive('orderedList'), quote: e.isActive('blockquote'), link: e.isActive('link'), table: e.isActive('table'), image: e.isActive('image') ? e.getAttributes('image') : null, chart: e.isActive('chart') ? e.getAttributes('chart') : null,
        align: block.textAlign ?? 'left', line: block.line, font: cleanFont(st.fontFamily) ?? base.font, size: toPt(st.fontSize) ?? block.fontSize ?? (level ? HEADINGS[level].size : base.size), color: hex(st.color) ?? (level ? HEADINGS[level].color : base.color), hl: hex(e.getAttributes('highlight').color),
      };
    },
  });
  const run = () => ed.chain().focus();
  // Copied look: the next text selected gets it.
  const [brush, setBrush] = useState<{ marks: { type: string; attrs: any }[]; para: Record<string, any> } | null>(null);
  useEffect(() => {
    if (!brush) return;
    let done = false;
    const dom = ed.view.dom, use = () => setTimeout(() => {
      // A double-click lifts the pointer twice; paint once.
      if (done || ed.state.selection.empty) return;
      done = true;
      let c = ed.chain().focus().unsetAllMarks();
      for (const m of brush.marks) c = c.setMark(m.type, m.attrs);
      c.updateAttributes('paragraph', brush.para).updateAttributes('heading', brush.para).run();
      setBrush(null);
    });
    const esc = (e: KeyboardEvent) => e.key === 'Escape' && setBrush(null);
    dom.style.cursor = 'copy'; dom.addEventListener('pointerup', use); addEventListener('keydown', esc);
    return () => { dom.style.cursor = ''; dom.removeEventListener('pointerup', use); removeEventListener('keydown', esc); };
  }, [brush, ed]);
  const copyLook = () => {
    if (brush) return setBrush(null);
    const { $from, $to, empty } = ed.state.selection, a = $from.parent.attrs;
    setBrush({ marks: (empty ? $from.marks() : $from.marksAcross($to) ?? $from.marks()).filter((m) => m.type.name !== 'link').map((m) => ({ type: m.type.name, attrs: m.attrs })), para: { textAlign: a.textAlign, line: a.line, before: a.before, after: a.after } });
  };
  const space = (k: 'before' | 'after', v: number | null) => run().updateAttributes('paragraph', { [k]: v }).updateAttributes('heading', { [k]: v }).run();
  const size = (n: number) => run().setFontSize(`${Math.max(1, Math.min(400, Math.round(n * 10) / 10))}pt`).run();
  const step = (d: 1 | -1) => size((d > 0 ? SIZES.find((x) => x > s.size) : [...SIZES].reverse().find((x) => x < s.size)) ?? s.size + d);
  const indent = (d: 1 | -1) => {
    if (s.bullet || s.number) return void (d > 0 ? run().sinkListItem('listItem') : run().liftListItem('listItem')).run();
    const t = s.level ? 'heading' : 'paragraph';
    run().updateAttributes(t, { indent: Math.max(0, (ed.getAttributes(t).indent ?? 0) + d * 36) || null }).run();
  };
  const styles: [string, () => void, boolean, React.CSSProperties][] = [
    ['Normal', () => run().setParagraph().run(), !s.level && !s.quote, {}],
    ...([1, 2, 3] as const).map((l): [string, () => void, boolean, React.CSSProperties] => [`Heading ${l}`, () => run().setHeading({ level: l }).run(), s.level === l, { fontSize: HEADINGS[l].size * 0.95 + 'pt' }]),
    ['Quote', () => run().toggleBlockquote().run(), s.quote, { fontStyle: 'italic' }],
  ];
  return (
    <>
      {doc && <Pop label="Style" text={s.quote ? 'Quote' : s.level ? `Heading ${s.level}` : 'Normal'} className="wide">{(close) => styles.map(([n, f, on, st]) => <Item key={n} on={on} style={st} onClick={() => { f(); close(); }}>{n}</Item>)}</Pop>}
      <FontPop value={s.font} base={base.font} onPick={(f) => { f === base.font ? run().unsetFontFamily().run() : run().setFontFamily(f).run(); }} />
      <Btn icon={Minus} label="Smaller text" onClick={() => step(-1)} />
      <Pop label="Text size" text={String(Math.round(s.size * 10) / 10)} className="size">{(close) => SIZES.map((n) => <Item key={n} on={n === s.size} onClick={() => { size(n); close(); }}>{n}</Item>)}</Pop>
      <Btn icon={Plus} label="Larger text" onClick={() => step(1)} />
      <Sep />
      <Btn icon={Paintbrush} label="Copy look" on={!!brush} onClick={copyLook} />
      <Btn icon={Bold} label="Bold" on={s.bold} onClick={() => run().toggleBold().run()} />
      <Btn icon={Italic} label="Italic" on={s.italic} onClick={() => run().toggleItalic().run()} />
      <Btn icon={Underline} label="Underline" on={s.underline} onClick={() => run().toggleUnderline().run()} />
      <Pop icon={Baseline} label="Text colour" swatch={s.color}>{(close) => <Colors value={s.color} none="Automatic" onPick={(c) => { c ? run().setColor(c).run() : run().unsetColor().run(); close(); }} />}</Pop>
      <Pop icon={Highlighter} label="Highlight" swatch={s.hl ?? 'transparent'}>{(close) => <Colors value={s.hl} none="No highlight" onPick={(c) => { c ? run().setHighlight({ color: c }).run() : run().unsetHighlight().run(); close(); }} />}</Pop>
      <Sep />
      <Pop icon={{ center: AlignCenter, right: AlignRight, justify: AlignJustify }[s.align as 'center'] ?? AlignLeft} label="Alignment and spacing">
        {(close) => (
          <>
            <div className="row">{([['left', AlignLeft], ['center', AlignCenter], ['right', AlignRight], ['justify', AlignJustify]] as const).map(([a, I]) => <Btn key={a} icon={I} label={`Align ${a}`} on={s.align === a} onClick={() => { run().setTextAlign(a).run(); close(); }} />)}</div>
            <h3>Line spacing</h3>
            {[1, 1.15, 1.5, 2, 3].map((n) => <Item key={n} on={s.line === n} onClick={() => { run().updateAttributes('paragraph', { line: n }).updateAttributes('heading', { line: n }).run(); close(); }}>{n}</Item>)}
            {doc && <><h3>Space between paragraphs</h3>
              {([['None', 0, 0], ['Small', 0, 6], ['Normal', 0, null], ['Large', 12, 12]] as const).map(([n, b, a]) => <Item key={n} onClick={() => { space('before', b || null); space('after', a); close(); }}>{n}</Item>)}</>}
          </>
        )}
      </Pop>
      <Btn icon={List} label="Bulleted list" on={s.bullet} onClick={() => run().toggleBulletList().run()} />
      <Btn icon={ListOrdered} label="Numbered list" on={s.number} onClick={() => run().toggleOrderedList().run()} />
      <Btn icon={Outdent} label="Decrease indent" onClick={() => indent(-1)} />
      <Btn icon={Indent} label="Increase indent" onClick={() => indent(1)} />
      <Sep />
      <Btn icon={Link2} label="Link" on={s.link} onClick={() => editLink(ed)} />
      {doc && (
        <>
          <Btn icon={ImageIcon} label="Insert picture" onClick={async () => { const im = await pickImage(); if (!im) return; const k = Math.min(1, doc.maxWidth / im.width); run().insertContent({ type: 'image', attrs: { src: im.src, width: Math.round(im.width * k), height: Math.round(im.height * k) } }).run(); }} />
          {s.image && <Pop label="Picture size" text="Picture" className="on">{(close) => [25, 50, 75, 100].map((p) => <Item key={p} onClick={() => { const w = Math.round((doc.maxWidth * p) / 100), a = s.image!; run().updateAttributes('image', { width: w, height: Math.round((w * (a.height || 1)) / (a.width || 1)) }).run(); close(); }}>{p}% of page width</Item>)}</Pop>}
          <ChartPop onPick={async (t) => { const chart = await editChart(sampleChart(t, 10), 'New chart'); if (chart) run().insertContent({ type: 'chart', attrs: { chart, width: Math.min(560, doc.maxWidth), height: Math.round(Math.min(560, doc.maxWidth) * 0.58) } }).run(); }} />
          {s.chart && <EditChartBtn onClick={async () => { const chart = await editChart(s.chart!.chart); if (chart) run().updateAttributes('chart', { chart }).run(); }} />}
          {s.chart && <Pop label="Chart size" text="Size" className="on">{(close) => [50, 75, 100].map((p) => <Item key={p} onClick={() => { const w = Math.round((doc.maxWidth * p) / 100), a = s.chart!; run().updateAttributes('chart', { width: w, height: Math.round((w * (a.height || 1)) / (a.width || 1)) }).run(); close(); }}>{p}% of page width</Item>)}</Pop>}
        </>
      )}
      {(doc || s.table) && (
        <Pop icon={Table2} label="Table" className={s.table ? 'on' : ''}>
          {(close) => { const go = (f: () => void) => () => { f(); close(); }; return s.table ? (
            <>
              <Item onClick={go(() => run().addRowBefore().run())}>Row above</Item><Item onClick={go(() => run().addRowAfter().run())}>Row below</Item>
              <Item onClick={go(() => run().addColumnBefore().run())}>Column left</Item><Item onClick={go(() => run().addColumnAfter().run())}>Column right</Item>
              <Item onClick={go(() => run().mergeOrSplit().run())}>Merge or split cells</Item>
              <Item icon={Trash2} onClick={go(() => run().deleteRow().run())}>Delete row</Item><Item icon={Trash2} onClick={go(() => run().deleteColumn().run())}>Delete column</Item>
              {doc && <Item icon={Trash2} danger onClick={go(() => run().deleteTable().run())}>Delete table</Item>}
              <h3>Cell colour</h3>
              <Colors none="None" onPick={(c) => { run().setCellAttribute('background', c).run(); close(); }} />
            </>
          ) : <TablePick onPick={(r, c) => { run().insertTable({ rows: r, cols: c, withHeaderRow: false }).run(); close(); }} />; }}
        </Pop>
      )}
      {doc && (
        <Pop icon={SquarePlus} label="Insert" text="Insert">
          {(close) => { const go = (f: () => void) => () => { close(); f(); }; return (
            <>
              <Item icon={PanelTop} onClick={go(doc.headFoot)}>Header, footer, page numbers…</Item>
              <Item icon={Quote} onClick={go(() => void editNote(ed))}>Footnote…</Item>
              <Item icon={ListTree} onClick={go(() => run().insertContent([{ type: 'toc', attrs: { title: 'Contents' } }, { type: 'paragraph' }]).run())}>Table of contents</Item>
              <Item icon={SeparatorHorizontal} onClick={go(() => run().insertContent([{ type: 'pageBreak' }]).run())}>Page break <small>Ctrl+Enter</small></Item>
              <Item icon={Minus} onClick={go(() => run().setHorizontalRule().run())}>Horizontal line</Item>
            </>
          ); }}
        </Pop>
      )}
      <Pop icon={Omega} label="Special characters">{() => <Symbols onPick={(c) => run().insertContent(c).run()} />}</Pop>
      <Pop label="More formatting" text="More">
        {(close) => { const go = (f: () => void) => () => { f(); close(); }; return (
          <>
            <Item icon={Strikethrough} on={s.strike} onClick={go(() => run().toggleStrike().run())}>Strikethrough</Item>
            <Item icon={Superscript} on={s.sup} onClick={go(() => run().unsetSubscript().toggleSuperscript().run())}>Superscript</Item>
            <Item icon={Subscript} on={s.sub} onClick={go(() => run().unsetSuperscript().toggleSubscript().run())}>Subscript</Item>
            <Item icon={RemoveFormatting} onClick={go(() => run().unsetAllMarks().run())}>Clear formatting</Item>
          </>
        ); }}
      </Pop>
    </>
  );
}
export function TablePick({ onPick }: { onPick: (rows: number, cols: number) => void }) {
  return <div className="tablepick" onPointerDown={(e) => e.preventDefault()}>{Array.from({ length: 36 }, (_, i) => <button key={i} type="button" aria-label={`${Math.floor(i / 6) + 1} rows by ${(i % 6) + 1} columns`} title={`${Math.floor(i / 6) + 1} × ${(i % 6) + 1}`} onClick={() => onPick(Math.floor(i / 6) + 1, (i % 6) + 1)} onPointerEnter={(e) => e.currentTarget.parentElement!.querySelectorAll('button').forEach((b, k) => b.classList.toggle('on', Math.floor(k / 6) <= Math.floor(i / 6) && k % 6 <= i % 6))} />)}</div>;
}
