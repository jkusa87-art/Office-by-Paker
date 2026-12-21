import { describe, it, expect } from 'vitest';
import { Evaluator, isErr } from '../src/sheets/formula';
import { newWorkbook, setCell, key } from '../src/sheets/model';

function sheetWith(rows: (string | number | null)[][]) {
  const wb = newWorkbook(); const sh = wb.sheets[0];
  rows.forEach((r, i) => r.forEach((v, j) => { if (v !== null) sh.cells[key(i, j)] = { v }; }));
  return { wb, sh };
}
const run = (f: string, rows: (string | number | null)[][] = []) => {
  const { wb, sh } = sheetWith(rows); sh.cells[key(20, 0)] = { f }; const ev = new Evaluator(wb); const v = ev.value(0, 20, 0); return isErr(v) ? v.code : v;
};
const data = [['Owoc', 'Ilość', 'Cena'], ['jabłko', 3, 2], ['gruszka', 5, 3], ['jabłko', 7, 4], ['śliwka', 2, 5]];

describe('funkcje arkusza', () => {
  it('wyszukiwanie', () => {
    expect(run('INDEX(A2:C5,2,3)', data)).toBe(3);
    expect(run('MATCH("gruszka",A2:A5,0)', data)).toBe(2);
    expect(run('XLOOKUP("śliwka",A2:A5,B2:B5)', data)).toBe(2);
    expect(run('XLOOKUP("x",A2:A5,B2:B5,"brak")', data)).toBe('brak');
    expect(run('HLOOKUP("Ilość",A1:C5,3,FALSE)', data)).toBe(5);
    expect(run('CHOOSE(2,"a","b","c")')).toBe('b');
  });
  it('warunkowe i statystyka', () => {
    expect(run('SUMIFS(B2:B5,A2:A5,"jabłko",C2:C5,">2")', data)).toBe(7);
    expect(run('COUNTIFS(A2:A5,"jabłko",B2:B5,">=3")', data)).toBe(2);
    expect(run('AVERAGEIFS(B2:B5,A2:A5,"jabłko")', data)).toBe(5);
    expect(run('MAXIFS(B2:B5,A2:A5,"jabłko")', data)).toBe(7);
    expect(run('SUMPRODUCT(B2:B5,C2:C5)', data)).toBe(3 * 2 + 5 * 3 + 7 * 4 + 2 * 5);
    expect(run('LARGE(B2:B5,2)', data)).toBe(5); expect(run('SMALL(B2:B5,1)', data)).toBe(2);
    expect(run('RANK(5,B2:B5)', data)).toBe(2);
    expect(run('STDEV(B2:B5)', data)).toBeCloseTo(2.2174, 3);
    expect(run('MODE(A1:A3)', [[1], [2], [2]])).toBe(2);
    expect(run('SLOPE(B2:B5,C2:C5)', data)).toBeCloseTo(-0.1, 5);
    expect(run('PERCENTILE(B2:B5,0.5)', data)).toBe(4);
  });
  it('tekst', () => {
    expect(run('FIND("a","Ala")')).toBe(3); expect(run('SEARCH("A","Ala")')).toBe(1);
    expect(run('SUBSTITUTE("a-b-c","-","+")')).toBe('a+b+c'); expect(run('SUBSTITUTE("a-b-c","-","+",2)')).toBe('a-b+c');
    expect(run('PROPER("ala ma KOTA")')).toBe('Ala Ma Kota'); expect(run('REPT("ab",3)')).toBe('ababab');
    expect(run('TEXTJOIN(", ",TRUE,"a","","b")')).toBe('a, b'); expect(run('REPLACE("abcdef",2,3,"X")')).toBe('aXef');
    expect(run('TEXT(1234.5,"0.00")')).toMatch(/1234[.,]50/); expect(run('VALUE("12,5")')).toBe(12.5);
    expect(run('EXACT("a","A")')).toBe(false);
  });
  it('logika i informacja', () => {
    expect(run('IFS(1>2,"a",2>1,"b")')).toBe('b'); expect(run('SWITCH(2,1,"x",2,"y","z")')).toBe('y');
    expect(run('IFNA(NA(),"ok")')).toBe('ok'); expect(run('ISNUMBER(5)')).toBe(true); expect(run('ISTEXT(5)')).toBe(false);
    expect(run('ISERROR(1/0)')).toBe(true); expect(run('XOR(TRUE,FALSE)')).toBe(true);
  });
  it('daty', () => {
    expect(run('DATE(2026,12,14)')).toBe(46370); expect(run('YEAR(46370)')).toBe(2026); expect(run('MONTH(46370)')).toBe(12); expect(run('DAY(46370)')).toBe(14);
    expect(run('WEEKDAY(46370,2)')).toBe(1); // poniedziałek
    expect(run('EDATE(DATE(2026,1,31),1)')).toBe(46081); // 28.02.2026
    expect(run('EOMONTH(DATE(2026,2,10),0)')).toBe(46081);
    expect(run('DAYS(DATE(2026,12,14),DATE(2026,12,1))')).toBe(13); expect(run('DATEDIF(DATE(2020,1,15),DATE(2026,3,10),"Y")')).toBe(6);
  });
  it('matematyka i finanse', () => {
    expect(run('TRUNC(-3.78,1)')).toBe(-3.7); expect(run('CEILING(2.1,0.5)')).toBe(2.5); expect(run('FLOOR(2.9,0.5)')).toBe(2.5);
    expect(run('GCD(12,18)')).toBe(6); expect(run('LCM(4,6)')).toBe(12); expect(run('FACT(5)')).toBe(120); expect(run('EVEN(3)')).toBe(4); expect(run('ODD(2)')).toBe(3);
    expect(run('LOG(100)')).toBe(2); expect(run('PRODUCT(2,3,4)')).toBe(24);
    expect(run('PMT(0.01,12,1000)') as number).toBeCloseTo(-88.8488, 3);
    expect(run('FV(0.01,12,-100)') as number).toBeCloseTo(1268.25, 2);
    expect(run('PV(0.01,12,-100)') as number).toBeCloseTo(1125.51, 2);
    expect(run('NPV(0.1,100,100)') as number).toBeCloseTo(173.55, 2);
  });
  it('polskie nazwy', () => {
    expect(run('SUMA.WARUNKÓW(B2:B5;A2:A5;"jabłko")'.replace(/;/g, ','), data)).toBe(10);
    expect(run('INDEKS(A2:C5,2,3)', data)).toBe(3); expect(run('PODAJ.POZYCJĘ("gruszka",A2:A5,0)', data)).toBe(2);
    expect(run('Z.WIELKIEJ.LITERY("ala")')).toBe('Ala'); expect(run('ROK(46370)')).toBe(2026);
  });
});

import { normalizeFormula } from '../src/sheets/formula';
describe('wpisywanie po polsku', () => {
  it('średniki i polskie nazwy', () => {
    const f = normalizeFormula('SUMA.WARUNKÓW(B2:B5;A2:A5;"jabłko")');
    expect(run(f.replace(/^=/, ''), data)).toBe(10);
    expect(normalizeFormula('JEŻELI(A1>1;"tak";"nie")').toUpperCase()).toContain('IF(');
  });
});

import { buildPivot } from '../src/sheets/pivot';
describe('tabela przestawna', () => {
  const d = [['Owoc', 'Region', 'Ilość'], ['jabłko', 'N', 3], ['gruszka', 'S', 5], ['jabłko', 'S', 7], ['jabłko', 'N', 2]];
  it('suma wg jednego pola', () => {
    expect(buildPivot(d, { rowField: 0, colField: null, valField: 2, fn: 'sum' })).toEqual([['Owoc', 'Suma: Ilość'], ['gruszka', 5], ['jabłko', 12], ['Razem', 17]]);
  });
  it('dwa pola, liczba i średnia', () => {
    const r = buildPivot(d, { rowField: 0, colField: 1, valField: 2, fn: 'sum' });
    expect(r[0].slice(1)).toEqual(['N', 'S', 'Razem']); expect(r[2]).toEqual(['jabłko', 5, 7, 12]); expect(r[3]).toEqual(['Razem', 5, 12, 17]);
    expect(buildPivot(d, { rowField: 0, colField: null, valField: 2, fn: 'avg' })[2][1]).toBe(4);
    expect(buildPivot(d, { rowField: 0, colField: null, valField: 2, fn: 'count' })[2][1]).toBe(3);
  });
});

describe('tablice rozlewane', () => {
  it('SORT/FILTER/UNIQUE/SEQUENCE', () => {
    const wb = newWorkbook(); const sh = wb.sheets[0];
    [[3, 'a'], [1, 'b'], [3, 'c'], [2, 'd']].forEach(([n, t], i) => { setCell(sh, i, 0, { v: n as number }); setCell(sh, i, 1, { v: t as string }); });
    setCell(sh, 0, 3, { f: 'SORT(A1:B4)' });
    setCell(sh, 0, 5, { f: 'UNIQUE(A1:A4)' });
    setCell(sh, 0, 6, { f: 'FILTER(A1:B4;A1:A4>2)' });
    setCell(sh, 0, 9, { f: 'SEQUENCE(2;2)' });
    const ev = new Evaluator(wb);
    expect([0, 1, 2, 3].map((r) => ev.value(0, r, 3))).toEqual([1, 2, 3, 3]);
    expect(ev.value(0, 3, 4)).toBe('c');
    expect([0, 1, 2].map((r) => ev.value(0, r, 5))).toEqual([3, 1, 2]);
    expect([ev.value(0, 0, 7), ev.value(0, 1, 7)]).toEqual(['a', 'c']);
    expect(ev.value(0, 1, 10)).toBe(4);
  });
});

import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';
describe('tablice w plikach', () => {
  const mk = () => { const wb = newWorkbook(); const sh = wb.sheets[0]; [3, 1, 2].forEach((n, i) => setCell(sh, i, 0, { v: n })); setCell(sh, 0, 2, { f: 'SORT(A1:A3)' }); return wb; };
  it('XLSX round trip', async () => {
    const wb = await importXlsx(await exportXlsx(mk())); const ev = new Evaluator(wb);
    expect([0, 1, 2].map((r) => ev.value(0, r, 2))).toEqual([1, 2, 3]);
  });
  it('ODS round trip', async () => {
    const wb = await importOds(await exportOds(mk())); const ev = new Evaluator(wb);
    expect([0, 1, 2].map((r) => ev.value(0, r, 2))).toEqual([1, 2, 3]);
  });
});

describe('notatki komórek', () => {
  const mk = () => { const wb = newWorkbook(); setCell(wb.sheets[0], 1, 1, { v: 5, note: 'Uwaga\nlinia 2' }); setCell(wb.sheets[0], 3, 0, { note: 'sama notatka' }); return wb; };
  it('XLSX', async () => { const wb = await importXlsx(await exportXlsx(mk())); expect(wb.sheets[0].cells['1,1'].note).toBe('Uwaga\nlinia 2'); expect(wb.sheets[0].cells['3,0'].note).toBe('sama notatka'); expect(wb.sheets[0].cells['1,1'].v).toBe(5); });
  it('ODS', async () => { const wb = await importOds(await exportOds(mk())); expect(wb.sheets[0].cells['1,1'].note).toBe('Uwaga\nlinia 2'); expect(wb.sheets[0].cells['3,0'].note).toBe('sama notatka'); expect(wb.sheets[0].cells['1,1'].v).toBe(5); });
});

it('averages only numeric matches and validates criteria dimensions', () => {
  const values = [[1,10],[1,'text'],[1,null],[1,20]];
  expect(run('AVERAGEIF(A1:A4,1,B1:B4)', values)).toBe(15);
  expect(run('AVERAGEIF(A2:A3,1,B2:B3)', values)).toBe('#DZIEL/0!');
  expect(run('SUMIFS(B1:B4,A1:A3,1)', values)).toBe('#ARG!');
  expect(run('COUNTIFS(A1:A2,1,A1:B1,1)', values)).toBe('#ARG!');
});

it('supports reverse, exact, wildcard and nearest XLOOKUP matches', () => {
  const values = [[10,'first'],[20,'second'],[10,'last']];
  expect(run('XLOOKUP(10,A1:A3,B1:B3,"?",0,-1)', values)).toBe('last');
  expect(run('XLOOKUP(16,A1:A3,B1:B3,"?",-1)', values)).toBe('first');
  expect(run('XLOOKUP(16,A1:A3,B1:B3,"?",1)', values)).toBe('second');
  expect(run('XLOOKUP("f*",B1:B3,A1:A3,"?")', values)).toBe('?');
  expect(run('XLOOKUP("f*",B1:B3,A1:A3,"?",2)', values)).toBe(10);
  expect(run('XLOOKUP(10,A1:A3,B1:B2)', values)).toBe('#ARG!');
});

it('returns multiple columns from XLOOKUP', () => {
  const {wb,sh} = sheetWith([[1,'A',10],[2,'B',20]]);
  sh.cells['3,0'] = {f:'XLOOKUP(2,A1:A2,B1:C2)'};
  const ev = new Evaluator(wb);
  expect(ev.value(0,3,0)).toBe('B');
  expect(ev.value(0,3,1)).toBe(20);
});

it('lookup distinguishes an empty result from an invalid index', () => {
  const rows = [['Apple','Bread'],['Orange',null]];
  expect(run('VLOOKUP("Or*",A1:B2,2,FALSE)',rows)).toBe(0);
  expect(run('HLOOKUP("Br?ad",A1:B2,2,FALSE)',rows)).toBe(0);
  expect(run('VLOOKUP("Apple",A1:B2,3,FALSE)',rows)).toBe('#ADR!');
  expect(run('HLOOKUP("Bread",A1:B2,0,FALSE)',rows)).toBe('#ARG!');
});

describe('calendar, array, statistical and conversion functions', () => {
  it('counts business days and skips repeated holidays and weekends in either direction', () => {
    const holidays = [[45292],[45292],[45298]];
    expect(run('NETWORKDAYS(45292;45298;A1:A3)',holidays)).toBe(4);
    expect(run('NETWORKDAYS(45298;45292;A1:A3)',holidays)).toBe(-4);
    expect(run('WORKDAY(45289;1;A1:A3)',holidays)).toBe(45293);
    expect(run('WORKDAY(45299;-5;A1:A3)',holidays)).toBe(45289);
    expect(run('WORKDAY(45292;10;A1:A3)',holidays)).toBe(45306);
  });
  it('uses ISO weeks, custom week starts and date remainders', () => {
    expect(run('ISOWEEKNUM(DATE(2021;1;1))')).toBe(53);
    expect(run('ISOWEEKNUM(DATE(2024;12;30))')).toBe(1);
    expect(run('WEEKDAY(DATE(2024;1;1);12)')).toBe(7);
    expect(run('WEEKDAY(45292;11)')).toBe(1);
    expect(run('WEEKDAY(45292;19)')).toBe('#LICZBA!');
    expect(run('DATEDIF(DATE(2022;1;10);DATE(2024;3;9);"YM")')).toBe(1);
    expect(run('DATEDIF(DATE(2022;1;10);DATE(2024;3;9);"YD")')).toBe(59);
  });
  it('calculates means and average absolute deviation', () => {
    expect(run('GEOMEAN(2;8)')).toBeCloseTo(4);
    expect(run('HARMEAN(2;6)')).toBeCloseTo(3);
    expect(run('AVEDEV(1;3;5)')).toBeCloseTo(4/3);
    expect(run('HARMEAN(0;1)')).toBe('#LICZBA!');
    expect(run('GEOMEAN(-1;2)')).toBe('#LICZBA!');
  });
  it('converts bases and Unicode scalar values', () => {
    expect(run('BASE(255;16;4)')).toBe('00FF');
    expect(run('BASE(0;2;256)')).toBe('#LICZBA!');
    expect(run('DECIMAL("ff";16)')).toBe(255);
    expect(run('DECIMAL("102";2)')).toBe('#LICZBA!');
    expect(run('UNICODE("Ł")')).toBe(321);
    expect(run('UNICHAR(321)')).toBe('Ł');
    expect(run('UNICODE("🐈")')).toBe(128008);
    expect(run('UNICHAR(128008)')).toBe('🐈');
    expect(run('UNICHAR(55296)')).toBe('#ARG!');
  });
  it('transposes and sorts columns, selects singletons and validates filters', () => {
    const a = [[3,1,3],[9,4,9]];
    expect(run('INDEX(TRANSPOSE(A1:C2);2;2)',a)).toBe(4);
    expect(run('INDEX(SORT(A1:C2;1;1;TRUE());2;1)',a)).toBe(4);
    expect(run('INDEX(UNIQUE(A1:C2;1;1);2;1)',a)).toBe(4);
    expect(run('FILTER(A1:C2;A1:B1)',a)).toBe('#ARG!');
    expect(run('INDEX(FILTER(A1:C2;A1:C1>1);2;2)',a)).toBe(9);
    expect(run('SORT(A1:C2;4)',a)).toBe('#ARG!');
  });
});

it('retains conversion formulas and quoted text after XLSX export and import', async () => {
  const {exportXlsx,importXlsx} = await import('../src/sheets/xlsx');
  const {wb,sh} = sheetWith([]);
  sh.cells['0,0'] = {f:'BASE(255,16,4)'};
  sh.cells['1,0'] = {f:'"UNICODE("'};
  const back = await importXlsx(await exportXlsx(wb));
  const ev = new Evaluator(back);
  expect(ev.value(0,0,0)).toBe('00FF');
  expect(ev.value(0,1,0)).toBe('UNICODE(');
});

it('obliczenia techniczne i finansowe', () => {
  for (const [formula, value] of Object.entries({
    'SINH(1)': 1.17520119, 'COSH(1)': 1.54308063, 'TANH(1)': 0.76159416,
    'ASINH(SINH(2))': 2, 'ACOSH(COSH(2))': 2, 'ATANH(TANH(2))': 2,
    'COT(PI()/4)': 1, 'SEC(PI()/3)': 2, 'CSC(PI()/6)': 2,
    'ACOT(-1)': 3*Math.PI/4, 'SQRTPI(PI())': Math.PI,
    'DELTA(2,2)': 1, 'GESTEP(-1)': 0, 'SLN(600,100,5)': 100,
    'SYD(700,100,3,2)': 200, 'EFFECT(0.1,2)': 0.1025, 'NOMINAL(0.1025,2)': 0.1
  })) expect(run(formula), formula).toBeCloseTo(value, 6);
  for (const f of ['ACOSH(0)','ATANH(1)','SQRTPI(-1)','SYD(5,1,2,3)','NOMINAL(1,0)','EFFECT(-1,2)'])
    expect(run(f), f).toBe('#LICZBA!');
  for (const f of ['COT(0)','CSC(0)','SLN(100,0,0)','DELTA(1/0)']) expect(run(f), f).toBe('#DZIEL/0!');
  expect(run('ISERR(NA())')).toBe(false);
  expect(run('ISERR(1/0)')).toBe(true);
  expect(run('ISNONTEXT("123")')).toBe(false);
  expect(run('ISNONTEXT(123)')).toBe(true);
});

const textCases: [string,string][] = [
  ['SUBSTITUTE("aaaa","aa","X",2)','aaX'],
  ['TRIM("  Ala  ma  kota  ")','Ala ma  kota'],
  ['PROPER("2małe-pSY")','2Małe-Psy'],
  ['RIGHT("abcd",0.5)',''],
  ['REPLACE("abcdef",2.9,1.9,"X")','aXcdef'],
  ['TEXTJOIN("-",TRUE,"a","","b")','a-b'],
  ['CONCAT("A","B")','AB'],
];
it('przelicza formuły tekstowe po zapisie i odczycie ODS',async()=>{
  const {exportOds,importOds}=await import('../src/sheets/ods');
  const wb=newWorkbook();
  textCases.forEach(([f],i)=>{wb.sheets[0].cells[key(i,0)]={f};});
  const {excelToOdf}=await import('../src/sheets/ods');
  expect(excelToOdf('TEXTJOIN("-",TRUE,"a","b")')).toContain('COM.MICROSOFT.TEXTJOIN(');
  expect(excelToOdf('CONCAT("A","B")')).toContain('COM.MICROSOFT.CONCAT(');
  const data=await exportOds(wb);
  const back=await importOds(data);
  const ev=new Evaluator(back);
  textCases.forEach(([f,expected],i)=>{
    expect(run(f),f).toBe(expected);
    expect(back.sheets[0].cells[key(i,0)].f).toBeTruthy();
    expect(ev.value(0,i,0),f).toBe(expected);
  });
});
it('propaguje błędy zamiast wstawiać kod błędu do wyniku tekstowego',()=>{
  for(const f of ['LEN(NA())','UPPER(NA())','LEFT(NA(),2)','EXACT(NA(),"")','CONCAT("a",NA())',
    'TEXTJOIN("-",TRUE,"a",NA())','SUBSTITUTE("abc","a",NA())','REPLACE("abc",1,2,NA())','SEARCH("a",NA())'])
    expect(run('IFERROR('+f+',"brak")'),f).toBe('brak');
});
it('odrzuca niepoprawne pozycje i zbyt duże wyniki tekstowe',()=>{
  for(const f of ['LEFT("abc",-1)','MID("abc",0,2)','RIGHT("abc",-2)','FIND("a","abc",0)',
    'SEARCH("","abc",6)','SUBSTITUTE("abc","a","b",0)','REPLACE("abc",0,1,"b")',
    'REPLACE("abc",1,-1,"b")','CONCAT(REPT("a",32767),"b")','TEXTJOIN("-",TRUE,REPT("a",32766),"b")',
    'SUBSTITUTE(REPT("a",20000),"a","zz")']) expect(run(f),f).toBe('#ARG!');
});

const series=[[1,3],[2,5],[3,7],[4,9],[5,11]];
const metrics:Record<string,number>={
 'DEVSQ(A1:A5)':10,'SKEW(A1:A5)':0,'KURT(A1:A5)':-1.2,
 'TRIMMEAN(A1:A5,0.4)':3,'STANDARDIZE(8,5,2)':1.5,
 'FISHER(0.5)':0.549306144334,'FISHERINV(0.5)':0.46211715726,
 'PHI(0)':0.398942280401,'GAUSS(1)':0.341344746069,
 'RSQ(B1:B5,A1:A5)':1,'COVAR(B1:B5,A1:A5)':4,'STEYX(B1:B5,A1:A5)':0,
 'FORECAST(7,B1:B5,A1:A5)':15,'SUMX2MY2(B1:B5,A1:A5)':230,
 'SUMX2PY2(B1:B5,A1:A5)':340,'SUMXMY2(B1:B5,A1:A5)':90,
};
it('statystyki i prognozy po zapisie ODS',async()=>{
 const {exportOds,importOds}=await import('../src/sheets/ods');
 const {wb,sh}=sheetWith(series);
 Object.keys(metrics).forEach((f,i)=>{sh.cells[key(i,2)]={f};});
 const bytes=await exportOds(wb);
 const ev=new Evaluator(await importOds(bytes));
 Object.entries(metrics).forEach(([f,v],i)=>{
   expect(run(f,series),f).toBeCloseTo(v,9);
   expect(ev.value(0,i,2),f).toBeCloseTo(v,9);
 });
 expect(run('TRIMMEAN(A1:A5,0.4)',[[1],[2],[3],[4],[100]])).toBe(3);
 expect(run('CORREL(A1:A5,B1:B4)',series)).toBe('#N/D!');
 expect(run('STEYX(A1:A2,B1:B2)',series)).toBe('#DZIEL/0!');
 expect(run('STANDARDIZE(1,2,0)')).toBe('#LICZBA!');
 expect(run('SKEW(1,1,1)')).toBe('#DZIEL/0!');
 expect(run('RSQ(A1:A3,B1:B3)',[[1,2],[2,3],[3,2]])).toBeCloseTo(0);
});

it('raty, amortyzacja i przepływy po zapisie arkusza',async()=>{
 const data=[[0.1,-1000],[0.05,100],[0,200],[null,900]];
 const expected:Record<string,number>={
  "FVSCHEDULE(1000,A1:A3)": 1155,
  "MIRR(B1:B4,0.1,0.12)": 0.07705645653067994,
  "RRI(2,100,121)": 0.1,
  "PDURATION(0.1,100,121)": 2,
  "ISPMT(0.1,1,4,1000)": -75,
  "DDB(1000,100,5,2)": 240,
  "NPER(0.1,0,-100,121)": 2,
  "IPMT(0.01,2,12,1000)": -9.211512113216584,
  "PPMT(0.01,1,12,1000)": -78.8487886783416,
  "CUMIPMT(0.01,12,1000,1,12,0)": -66.18546414009916,
  "CUMPRINC(0.01,12,1000,1,12,1)": -1000
};
 const {wb,sh}=sheetWith(data);
 Object.keys(expected).forEach((f,i)=>{ sh.cells[key(i,2)]={f}; });
 const {exportOds,importOds}=await import('../src/sheets/ods');
 const {exportXlsx,importXlsx}=await import('../src/sheets/xlsx');
 const bytes=await exportOds(wb);
 const ods=new Evaluator(await importOds(bytes));
 const xlsx=new Evaluator(await importXlsx(await exportXlsx(wb)));
 Object.entries(expected).forEach(([f,value],i)=>{
   expect(run(f,data),f).toBeCloseTo(value,8);
   expect(ods.value(0,i,2),f).toBeCloseTo(value,8);
   expect(xlsx.value(0,i,2),f).toBeCloseTo(value,8);
 });
 expect(run('IPMT(0.1,1,6,100,0,1)')).toBe(0);
 expect(run('PPMT(0,2,10,100)')).toBe(-10);
 expect(run('NPER(0,-10,100)')).toBe(10);
 expect(run('DDB(100,90,5,1)')).toBe(10);
 expect(run('MIRR(A1:A3,0.1,0.1)',data)).toBe('#DZIEL/0!');
 for(const f of ['IPMT(0.05,0,5,100)','RRI(0,1,2)','PDURATION(0,1,2)','CUMPRINC(0.1,12,100,7,3,0)'])
   expect(run(f)).toBe('#LICZBA!');
 for(const due of [0,1]) {
   const sum=[2,3,4,5].reduce((s,k)=>s+Number(run('IPMT(0.01,'+k+',12,1000,0,'+due+')')),0);
   expect(run('CUMIPMT(0.01,12,1000,2,5,'+due+')')).toBeCloseTo(sum,8);
 }
});
