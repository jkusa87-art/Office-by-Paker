import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,setCell,type Cell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {copyShiftedCell,planSingleCellWrite} from '../src/sheets/fill';
import {validateInput,type Validation} from '../src/sheets/rules';
import {slideChartXml} from '../src/sheets/xlsx-chart';
import {scatterXValues} from '../src/sheets/chart';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';

it('P12-018: internal clipboard reference shifting discards stale unsupported-formula caches but not literal values or unchanged cut caches',()=>{
  const source:Cell={f:'UNKNOWN_FUNCTION(A1)',v:123,note:'note',s:{b:true}};
  const shifted=copyShiftedCell(source,0,1)!;
  expect(shifted).toMatchObject({f:'UNKNOWN_FUNCTION(B1)',note:'note',s:{b:true}});
  expect(shifted.v).toBeUndefined();expect(source.v).toBe(123);
  expect(copyShiftedCell(source,0,0)?.v).toBe(123);
  expect(copyShiftedCell({v:123},3,4)?.v).toBe(123);
  const wb=newWorkbook();setCell(wb.sheets[0],0,1,shifted);
  expect(String(new Evaluator(wb).value(0,0,1))).toBe('#NAZWA?');
});

it('P12-019: list validation compares real stored text including spaces rather than rejecting a legitimate padded choice',async()=>{
  const rule:Validation={kind:'list',items:[' Alpha ','Beta',' '],r1:0,c1:0,r2:1,c2:0};
  expect(validateInput(rule,' alpha ',false)).toBeNull();
  expect(validateInput(rule,'Beta ',false)).not.toBeNull();
  expect(validateInput(rule,'Alpha',false)).not.toBeNull();
  expect(validateInput(rule,' ',false)).toBeNull();
  expect(validateInput(rule,'',false)).toBeNull();
  const wb=newWorkbook();wb.sheets[0].dv=[rule];
  expect(planSingleCellWrite(wb,0,0,0,{v:' Alpha '}).ok).toBe(true);
  expect(planSingleCellWrite(wb,0,0,0,{v:'Alpha'}).ok).toBe(false);
  const back=await importXlsx(await exportXlsx(wb));
  expect(back.sheets[0].dv?.[0].items).toEqual(rule.items);
  expect(planSingleCellWrite(back,0,0,0,{v:' Alpha '}).ok).toBe(true);

});

it('P12-020: scatter chart numeric X coordinates and gaps are emitted as native numeric caches and preserve their X/Y cell source',async()=>{
  const cats=['1.5','missing','10'];
  expect(scatterXValues(cats).values).toEqual([1.5,NaN,10]);
  expect(scatterXValues(['A','B']).values).toEqual([1,2]);
  const xml=slideChartXml({type:'scatter',title:'XY',cats,series:[{name:'Y',vals:[2,4,8]}]});
  const x=/<c:xVal>(.*?)<\/c:xVal>/.exec(xml)![1];
  expect(x).toContain('<c:numRef>');expect(x).not.toContain('<c:strRef>');
  expect(x).toContain('<c:pt idx="0"><c:v>1.5</c:v></c:pt>');
  expect(x).toContain('<c:pt idx="2"><c:v>10</c:v></c:pt>');
  expect(x).not.toContain('<c:pt idx="1">');
  const y=/<c:yVal>(.*?)<\/c:yVal>/.exec(xml)![1];expect(y).not.toContain('<c:pt idx="1">');
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'X'});setCell(sh,0,1,{v:'Y'});
  [1.5,null,10].forEach((v,i)=>{if(v!==null)setCell(sh,i+1,0,{v});setCell(sh,i+1,1,{v:[2,4,8][i]});});
  sh.charts=[{id:'xy',type:'scatter',title:'XY',r1:0,c1:0,r2:3,c2:1,x:250,y:70,w:440,h:260}];
  const bytes=await exportXlsx(wb),z=await JSZip.loadAsync(bytes);
  expect(await z.file('xl/charts/chart1.xml')!.async('string')).toContain('<c:xVal><c:numRef>');
  const back=await importXlsx(bytes);
  expect(back.sheets[0].charts?.[0]).toMatchObject({type:'scatter',r1:0,c1:0,r2:3,c2:1});
});
