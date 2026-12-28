import { mkdirSync, readFileSync, writeFileSync } from 'fs';
import JSZip from 'jszip';
import { describe, expect, test } from 'vitest';
import { openFile, saveFile } from '../src/formats';
import { Calc } from '../src/sheet/formula';
import { dedupe, pivot, setCells, setSheet, shiftLines } from '../src/sheet/ops';
import { choices, filteredOut, refuse, Rules, shown } from '../src/sheet/rules';
import { newSheet, type Sheet, type SheetData } from '../src/types';

const OUT = process.env.OUT;
if (OUT) mkdirSync(OUT, { recursive: true });
const data: (string | number)[][] = [['Region', 'Item', 'Units'], ['North', 'Tea', 5], ['South', 'Tea', 9], ['North', 'Milk', 2], ['South', 'Milk', 7], ['East', 'Tea', 9]];
function book(): SheetData {
  const s = newSheet('My data');
  data.forEach((r, i) => r.forEach((v, c) => ((s.rows[i] ??= {})[c] = { v })));
  s.rows[1][0].n = 'Check this\nwith <Sam> & Co'; s.rows[8] = { 4: { n: 'On an empty cell' } };
  const q = (r1: number, c1: number, r2: number, c2: number) => [{ r1, c1, r2, c2 }];
  return {
    kind: 'sheet', styles: [{}], names: { Units: "'My data'!$C$2:$C$6" },
    sheets: [{
      ...s, freeze: { r: 1, c: 2 }, filter: { r1: 0, c1: 0, r2: 5, c2: 2, cols: { 0: ['North', 'East'] } },
      conds: [
        { at: q(1, 2, 5, 2), kind: 'cell', op: '>', a: '6', style: { bg: '#ffcccc', b: true } }, { at: q(1, 2, 5, 2), kind: 'cell', op: 'between', a: '1', b: '3', style: { color: '#ff0000' } },
        { at: q(1, 0, 5, 1), kind: 'formula', a: '$C2=9', style: { i: true } }, { at: q(1, 1, 5, 1), kind: 'text', a: 'mil', style: { bg: '#00ff00' } }, { at: q(1, 0, 5, 0), kind: 'dup', style: { u: true } },
        { at: q(1, 2, 5, 2), kind: 'top', a: '2', style: { s: true } }, { at: q(1, 2, 5, 2), kind: 'scale', colors: ['#f8696b', '#ffeb84', '#63be7b'] }, { at: q(1, 2, 5, 2), kind: 'bar', colors: ['#638ec6'] },
      ],
      valids: [{ at: q(1, 0, 500, 0), kind: 'list', op: '=', a: '"North,South,East"' }, { at: q(1, 1, 5, 1), kind: 'list', op: '=', a: 'Lists!$A$1:$A$3', message: 'Pick a product' }, { at: q(1, 2, 5, 2), kind: 'whole', op: 'between', a: '0', b: '100' }, { at: q(1, 5, 5, 5), kind: 'length', op: '<=', a: '8' }],
    }, { ...newSheet('Lists'), rows: { 0: { 0: { v: 'Tea' } }, 1: { 0: { v: 'Milk' } }, 2: { 0: { v: 'Bread, sliced' } } } }],
  };
}
const facts = (s: Sheet) => ({ freeze: s.freeze, filter: s.filter, conds: s.conds, valids: s.valids?.slice().sort((a, b) => a.at[0].c1 - b.at[0].c1), notes: [s.rows[1][0].n, s.rows[8]?.[4]?.n] });

describe('Rules', () => {
  test('filters hide rows by what they show', () => { const b = book(); expect([...filteredOut(b, new Calc(b), 0)]).toEqual([2, 4]); });
  test('colour rules', () => {
    const b = book(), r = new Rules(b, new Calc(b), 0);
    expect(r.look(2, 2)).toMatchObject({ style: { bg: '#ffcccc', b: true, s: true }, bar: { part: 1 } });
    expect(r.look(3, 2)!.style).toMatchObject({ color: '#ff0000', bg: '#f8696b' });
    expect(r.look(3, 1)!.style).toEqual({ bg: '#00ff00' });
    expect(r.look(5, 0)!.style).toEqual({ i: true });
    expect(r.look(1, 0)!.style).toEqual({ u: true });
    expect(r.look(0, 0)).toBeNull();
  });
  test('limits', () => {
    const b = book(), c = new Calc(b), s = b.sheets[0];
    expect(choices(b, c, 0, s.valids![1])).toEqual(['Tea', 'Milk', 'Bread, sliced']);
    expect(refuse(b, c, 0, 1, 0, 'west')).toBeTruthy(); expect(refuse(b, c, 0, 1, 0, 'south')).toBeNull();
    expect(refuse(b, c, 0, 1, 1, 'Fish')).toBe('Pick a product');
    expect(refuse(b, c, 0, 1, 2, 101)).toMatch(/whole number between 0 and 100/); expect(refuse(b, c, 0, 1, 2, 1.5)).toBeTruthy(); expect(refuse(b, c, 0, 1, 2, 50)).toBeNull();
    expect(refuse(b, c, 0, 1, 5, 'much too long')).toBeTruthy(); expect(refuse(b, c, 0, 1, 2, null)).toBeNull();
  });
  test('rules follow inserted and deleted lines', () => {
    const down = shiftLines(book(), 0, 'r', 0, 2).sheets[0];
    expect(down.conds![0].at[0]).toEqual({ r1: 3, c1: 2, r2: 7, c2: 2 }); expect(down.conds![2].a).toBe('$C4=9'); expect(down.filter).toMatchObject({ r2: 7 });
    const left = shiftLines(book(), 0, 'c', 0, -1).sheets[0];
    expect(left.filter).toEqual({ r1: 0, c1: 0, r2: 5, c2: 1, cols: {} }); expect(left.valids).toHaveLength(3); expect(left.conds!.some((k) => k.kind === 'dup')).toBe(false);
  });
  test('repeated rows and summaries', () => {
    const b = book(), t = (x: SheetData) => (r: number, c: number) => shown(x, new Calc(x), 0, r, c), [d, n] = dedupe(b, 0, { r1: 1, c1: 1, r2: 5, c2: 1 }, t(b));
    expect(n).toBe(3); expect(d.sheets[0].rows[2][1].v).toBe('Milk'); expect(d.sheets[0].rows[3][1]).toBeUndefined();
    const c = new Calc(b), p = pivot(b, 0, { r1: 0, c1: 0, r2: 5, c2: 2 }, 0, 1, 2, 'SUM', (r, k) => c.get(0, r, k) as any, t(b));
    if (typeof p === 'string') throw p;
    const x = { ...b, sheets: [...b.sheets, p.sheet] }, k = new Calc(x), row = (r: number) => [0, 1, 2, 3].map((q) => k.get(2, r, q));
    expect([0, 1, 2, 3, 4].map(row)).toEqual([['Region', 'Milk', 'Tea', 'Total'], ['East', 0, 9, 9], ['North', 2, 5, 7], ['South', 7, 9, 16], ['Total', 9, 23, 32]]);
  });
});

for (const ext of ['xlsx', 'ods', 'fods']) test(`filters, rules, limits, notes and frozen panes survive .${ext}`, async () => {
  const b = await saveFile({ name: 'x', data: book(), lossy: [] }, ext);
  if (OUT) writeFileSync(`${OUT}/rules.${ext}`, b);
  const p = await openFile('x.' + ext, b), d = p.data as SheetData;
  const want = facts(book().sheets[0]);
  const got = facts(d.sheets[0]);
  expect(got).toEqual(want);
  expect(d.names?.Units?.replace(/\$/g, '')).toBe("'My data'!C2:C6");
  expect(p.lossy).toEqual([]);
  // Taking everything off again leaves nothing behind.
  const s = d.sheets[0], bare = setSheet(d, 0, { ...setCells(s, [{ r: 1, c: 0, cell: { v: 'North' } }, { r: 8, c: 4, cell: undefined }]), freeze: undefined, filter: undefined, conds: undefined, valids: undefined });
  const back = (await openFile('x.' + ext, await saveFile({ ...p, data: { ...bare, names: {} } }, ext))).data as SheetData;
  expect(JSON.stringify([facts(back.sheets[0]), back.names ?? {}])).toBe('[{"notes":[null,null]},{}]');
});
test('a workbook from Excel keeps rules it has that we do not show', async () => {
  const src = await saveFile({ name: 'x', data: book(), lossy: [] }, 'xlsx'), z = await JSZip.loadAsync(src), f = 'xl/worksheets/sheet1.xml';
  z.file(f, (await z.file(f)!.async('string')).replace('<dataValidations', '<conditionalFormatting sqref="C2:C6"><cfRule type="iconSet" priority="20"><iconSet><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting><dataValidations'));
  const p = await openFile('x.xlsx', await z.generateAsync({ type: 'uint8array' })), d = p.data as SheetData;
  d.sheets[0].conds = d.sheets[0].conds!.slice(1);
  const x = await (await JSZip.loadAsync(await saveFile(p, 'xlsx'))).file(f)!.async('string');
  expect(x).toContain('iconSet'); expect(x.match(/<cfRule/g)).toHaveLength(8);
});
test('notes and conditions in the sample workbook are read', async () => {
  const d = (await openFile('x.xlsx', new Uint8Array(readFileSync('test/fixtures/x.xlsx')))).data as SheetData;
  expect(Object.values(d.sheets[0].rows).some((r) => Object.values(r).some((c) => c.n))).toBe(true);
});
