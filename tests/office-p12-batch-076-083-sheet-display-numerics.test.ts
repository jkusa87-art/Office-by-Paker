import {expect,it} from 'vitest';
import {newWorkbook,setCell,parseInput} from '../src/sheets/model';
import {Evaluator,Err} from '../src/sheets/formula';
import {formatValue} from '../src/sheets/format';
import {readChartData,chartSvg} from '../src/sheets/chart';

function calc(f:string, setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
  const wb=newWorkbook();setup?.(wb);setCell(wb.sheets[0],0,5,{f});
  return new Evaluator(wb).value(0,0,5);
}

it('P12-076: numeric format sections choose explicit comparisons in order, then their fallback',()=>{
  const fmt='[>=100]0" duże";[>=10]0.0" średnie";0.00" małe";"ID: "@';
  expect(formatValue(100,fmt)).toBe('100 duże');
  expect(formatValue(20,fmt)).toBe('20,0 średnie');
  expect(formatValue(9,fmt)).toBe('9,00 małe');
  expect(formatValue('abc',fmt)).toBe('ID: abc');
  expect(formatValue(50,'[>100]0;[<10]0')).toBe('########');
  expect(formatValue(5,'[=5]General;0.00')).toBe('5');
  expect(formatValue(8,'0" [>9]"')).toBe('8 [>9]');
});

it('P12-077: standalone literal number formats hide or replace only numeric display, preserving value and text',()=>{
  expect(formatValue(123,'""')).toBe('');
  expect(formatValue(-123,'"ukryte"')).toBe('ukryte');
  expect(formatValue(123,'"—"')).toBe('—');
  expect(formatValue('tekst','""')).toBe('tekst');
  expect(formatValue(45,'0" szt."')).toBe('45 szt.');
});

it('P12-078: re-entering a clock keeps selected clock display format but not a stale date format or duration',()=>{
  const cell=parseInput('13:05',{s:{fmt:'h:mm AM/PM',b:true}})!;
  expect(cell.s?.fmt).toBe('h:mm AM/PM');
  expect(cell.s?.b).toBe(true);
  expect(formatValue(cell.v!,cell.s?.fmt)).toBe('1:05 PM');
  expect(parseInput('13:05',{s:{fmt:'hh:mm:ss'}})?.s?.fmt).toBe('hh:mm:ss');
  expect(parseInput('26:05',{s:{fmt:'hh:mm'}})?.s?.fmt).toBe('[hh]:mm');
  expect(parseInput('13:05',{s:{fmt:'dd.mm.yyyy hh:mm:ss'}})?.s?.fmt).toBe('hh:mm');
});

it('P12-079: an error or logical data in the first chart row cannot erase accompanying numeric measurements as headers',()=>{
  const rows=[[new Err('#DZIEL/0!'),10],[5,20],[true,30]];
  const data=readChartData((r,c)=>rows[r][c],{r1:0,c1:0,r2:2,c2:1,type:'line'});
  expect(data.meta?.headerRow).toBe(false);
  expect(data.series[data.series.length-1].vals).toEqual([10,20,30]);
  const headers=[['A','B'],[1,2],[3,4]];
  expect(readChartData((r,c)=>headers[r][c],{r1:0,c1:0,r2:2,c2:1}).meta?.headerRow).toBe(true);
});

it('P12-080: an unpaired invalid scatter X or missing Y does not stretch either plot axis',()=>{
  const d={type:'scatter' as const,title:'Pary'};
  const a={cats:['1','invalid','2','999999999'],series:[{name:'Y',vals:[2,1e20,4,0],missing:[false,false,false,true]}]};
  const b={cats:['1','invalid','2','9'],series:[{name:'Y',vals:[2,5,4,0],missing:[false,false,false,true]}]};
  const svg=chartSvg(d,a,400,240);
  expect(svg).toBe(chartSvg(d,b,400,240));
  expect(svg).toMatch(/: 1 ; 2/);expect(svg).toMatch(/: 2 ; 4/);
});

it('P12-081: COUNTBLANK distinguishes invalid references from blank cells and accepts one range',()=>{
  const setup=(wb:ReturnType<typeof newWorkbook>)=>{
    const sh=wb.sheets[0];setCell(sh,0,0,{v:0});setCell(sh,1,0,{f:'""'});setCell(sh,2,0,{f:'1/0'});
  };
  expect(calc('COUNTBLANK(A1:A4)',setup)).toBe(2);
  expect(String(calc('COUNTBLANK(Missing!A1:A2)'))).toBe('#ADR!');
  expect(String(calc('COUNTBLANK(A1:C1000000)'))).toBe('#ADR!');
  expect(String(calc('COUNTBLANK()'))).toBe('#ARG!');
  expect(String(calc('COUNTBLANK(A1,A2)'))).toBe('#ARG!');
  expect(String(calc('COUNTBLANK(12)'))).toBe('#ARG!');
});

it('P12-082: SUMSQ scales subnormal squares before they disappear and retains normal/error results',()=>{
  expect(calc('SUMSQ(3,4)')).toBe(25);
  expect(calc('SUMSQ(1e-162,1e-162,1e-162,1e-162,1e-162,1e-162,1e-162,1e-162)')).toBe(1e-323);
  expect(String(calc('SUMSQ(1e308)'))).toBe('#LICZBA!');
  expect(String(calc('SUMSQ(1/0,2)'))).toBe('#DZIEL/0!');
});

it('P12-083: HARMEAN does not collapse positive subnormal data to zero or overflow reciprocal',()=>{
  const tiny=calc('HARMEAN(1e-310,2e-310)');
  expect(typeof tiny).toBe('number');
  expect((tiny as number)/1e-310).toBeCloseTo(4/3,10);
  expect(calc('HARMEAN(2,8)')).toBe(3.2);
  expect(String(calc('HARMEAN(0,1)'))).toBe('#LICZBA!');
});
