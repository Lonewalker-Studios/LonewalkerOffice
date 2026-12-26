import { expect, test } from 'vitest';
import { adjustFormula, Calc, FErr, format, parseInput, shiftFormula } from '../src/sheet/formula';
import { shiftLines } from '../src/sheet/ops';
import { newBook, type SheetData } from '../src/types';

function calc(f: string, cells: Record<string, any> = {}): any {
  const b = newBook();
  const put = (a: string, v: any) => { const m = /([A-Z]+)(\d+)/.exec(a)!; (b.sheets[0].rows[+m[2] - 1] ??= {})[m[1].charCodeAt(0) - 65] = typeof v === 'string' && v[0] === '=' ? { f: v.slice(1) } : { v }; };
  for (const k in cells) put(k, cells[k]);
  put('Z99', '=' + f);
  const v = new Calc(b).get(0, 98, 25);
  return v instanceof FErr ? v.code : v;
}
const D = { A1: 1, A2: 2, A3: 3, B1: 'x', B2: 'y', B3: 'x', C1: 10, C2: 20, C3: 30 };
test.each([
  ['1+2*3', 7], ['-2^2', 4], ['2^3^2', 64], ['10%*50', 5], ['"a"&1', 'a1'], ['1/0', '#DIV/0!'], ['1=1', true], ['"A"="a"', true], ['NOPE(1)', '#NAME?'],
  ['SUM(A1:A3)', 6], ['SUM(A:A)', 6], ['AVERAGE(A1:A3,6)', 3], ['MAX(A1:C3)', 30], ['COUNT(A1:B3)', 3], ['COUNTA(A1:D3)', 9],
  ['SUMIF(B1:B3,"x",C1:C3)', 40], ['SUMIFS(C1:C3,B1:B3,"x",A1:A3,">1")', 30], ['COUNTIF(A1:A3,">=2")', 2], ['AVERAGEIF(B1:B3,"x",C1:C3)', 20],
  ['VLOOKUP(2,A1:C3,3,FALSE)', 20], ['VLOOKUP(9,A1:C3,3,FALSE)', '#N/A'], ['VLOOKUP(2.5,A1:C3,3)', 20], ['INDEX(C1:C3,MATCH("y",B1:B3,0))', 20], ['XLOOKUP(3,A1:A3,C1:C3)', 30], ['XLOOKUP(9,A1:A3,C1:C3,"no")', 'no'],
  ['SUMPRODUCT(A1:A3*C1:C3)', 140], ['SUMPRODUCT((B1:B3="x")*C1:C3)', 40], ['IF(A1>0,"y",1/0)', 'y'], ['IFERROR(1/0,5)', 5], ['IFS(A1>5,1,TRUE,2)', 2],
  ['ROUND(2.345,2)', 2.35], ['ROUND(-1.5,0)', -2], ['ROUNDUP(1.01,1)', 1.1], ['MOD(-3,2)', 1], ['INT(-1.5)', -2], ['ROUND(1234,-2)', 1200],
  ['DATE(2024,2,30)', 45352], ['YEAR(45352)', 2024], ['EOMONTH(DATE(2024,1,31),1)', 45351], ['EDATE(DATE(2024,1,31),1)', 45351], ['WEEKDAY(DATE(2024,1,1))', 2], ['TEXT(1234.5,"#,##0.00")', '1,234.50'], ['TEXT(DATE(2024,3,5),"d mmm yyyy")', '5 Mar 2024'],
  ['LEFT("hello",2)&RIGHT("hello",2)&MID("hello",2,3)', 'heloell'], ['SUBSTITUTE("aXbX","X","-")', 'a-b-'], ['TEXTJOIN(",",TRUE,B1:B3)', 'x,y,x'], ['FIND("l","hello")', 3], ['SEARCH("L*o","hello")', 3],
  ['PMT(0.05/12,360,-200000)', 1073.6432], ['STDEV.S(A1:A3)', 1], ['STDEV(A1:A3)', 1], ['OFFSET(A1,1,2)', 20], ['INDIRECT("C"&3)', 30], ['SUBTOTAL(9,C1:C3)', 60], ['SUM({1,2;3,4})', 10], ['Z99', '#CYCLE!'], ['SUM(Nope!A1)', '#REF!'], ['A9', 0], ['CHOOSE(2,"a","b")', 'b'],
])('%s', (f, want) => { const v = calc(f, D); typeof want === 'number' && typeof v === 'number' ? expect(v).toBeCloseTo(want, 3) : expect(v).toBe(want); });

test('long dependency chains do not overflow', () => {
  const b = newBook();
  b.sheets[0].rows[0] = { 0: { v: 1 } };
  for (let i = 1; i < 30000; i++) b.sheets[0].rows[i] = { 0: { f: `A${i}+1` } };
  expect(new Calc(b).get(0, 29999, 0)).toBe(30000);
});
test('references move correctly', () => {
  expect(shiftFormula('A1+$B$2+C$3&"A1"', 1, 1)).toBe('B2+$B$2+D$3&"A1"');
  expect(shiftFormula('A1', -1, 0)).toBe('#REF!');
  expect(shiftFormula('SUM(A:A)+LOG10(A1)', 0, 1)).toBe('SUM(B:B)+LOG10(B1)');
  expect(adjustFormula("SUM(A1:A5)+Other!A3", 'S', 'S', 'r', 2, 1)).toBe('SUM(A1:A6)+Other!A3');
  expect(adjustFormula('SUM(A1:A5)+A3', 'S', 'S', 'r', 2, -1)).toBe('SUM(A1:A4)+#REF!');
  const b = newBook();
  b.sheets[0].rows = { 0: { 0: { v: 1 } }, 1: { 0: { v: 2 } }, 2: { 0: { f: 'SUM(A1:A2)' } } };
  const c = shiftLines(b, 0, 'r', 1, 2) as SheetData;
  expect(c.sheets[0].rows[4][0].f).toBe('SUM(A1:A4)');
});
test('typed input', () => {
  expect(parseInput('1,234.5')).toEqual({ v: 1234.5, nf: '#,##0.00' });
  expect(parseInput('12%')).toEqual({ v: 0.12, nf: '0%' });
  expect(parseInput('2024-02-30').v).toBe('2024-02-30');
  expect(parseInput('2024-03-01').v).toBe(45352);
  expect(parseInput('3:30 pm').v).toBeCloseTo(0.6458, 3);
  expect(parseInput('1-2').v).toBe('1-2');
  expect(format(45352, 'yyyy-mm-dd').text).toBe('2024-03-01');
  expect(format(-5, '#,##0;[Red]-#,##0')).toEqual({ text: '-5', color: 'red' });
});
