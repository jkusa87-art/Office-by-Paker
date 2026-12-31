import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {chartSvg} from '../src/sheets/chart';
import {transformTable} from '../src/writer/tableOperationsModel';
import type {PMNode} from '../src/io/util';
import {newDeck,type El} from '../src/slides/model';
import {findSlideMatches,replaceSlideMatches} from '../src/slides/search';

it('P18-021: missing mandatory or surplus scalar math/time arguments are not silently replaced with zero',()=>{
 const evaluate=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
 for(const f of ['ATAN2(1)','ATAN2(1,0,2)','TRUNC()','TRUNC(5,1,7)','HOUR()','MINUTE(0,1)','SECOND(0,1)'])expect(String(evaluate(f)),f).toBe('#ARG!');
 expect(evaluate('ATAN2(1,0)')).toBe(0);
 expect(evaluate('TRUNC(-1.29,1)')).toBe(-1.2);
 expect(evaluate('HOUR(0.5)')).toBe(12);
});
it('P18-022: charts with cached missing samples show no-data state, while an actual zero remains a measurement',()=>{
 const data={cats:['A','B'],series:[{name:'S',vals:[0,0],missing:[true,true]}]};
 for(const type of ['column','line','bar','area','scatter'] as const){
  expect(chartSvg({type,title:''},data,400,240)).toContain('Brak danych liczbowych w zakresie');
  expect(chartSvg({type,title:''},{...data,series:[{name:'S',vals:[0,0],missing:[false,true]}]},400,240)).not.toContain('Brak danych liczbowych w zakresie');
 }
});
it('P18-023: numeric Writer table sorting compares signed decimal values, not the number of fractional digits',()=>{
 const values=['1.2','1.10','-1,2','-1,10','1,10',''];
 const row=(v:string):PMNode=>({type:'tableRow',content:[{type:'tableCell',content:[{type:'paragraph',content:v?[{type:'text',text:v}]:[]}]}]});
 const table:PMNode={type:'table',content:values.map(row)};
 const read=(table:PMNode)=>table.content!.map(r=>r.content![0].content![0].content?.[0]?.text??'');
 expect(read(transformTable(table,{row:0,column:0},'sort-asc')!.table)).toEqual(['-1,2','-1,10','1.10','1,10','1.2','']);
 expect(read(transformTable(table,{row:0,column:0},'sort-desc')!.table)).toEqual(['1.2','1.10','1,10','-1,10','-1,2','']);
 expect(read(table)).toEqual(values);
 const precise=['9007199254740993','9007199254740992','0.00000000000000000002','0.00000000000000000001','-0','0'];
 const exact:PMNode={type:'table',content:precise.map(row)};
 expect(read(transformTable(exact,{row:0,column:0},'sort-asc')!.table)).toEqual(['-0','0','0.00000000000000000001','0.00000000000000000002','9007199254740992','9007199254740993']);
});
it('P18-024: presentation replace rejects ill-formed Unicode atomically and still accepts supplementary characters',()=>{
 const d=newDeck();const el:El={id:'unicode',type:'text',x:10,y:15,w:160,h:70,paras:[{runs:[{t:'Alpha Alpha'}]}]};d.slides[0].els=[el];
 const hits=findSlideMatches(d,'Alpha','text').hits;
 const before=JSON.stringify(d);
 for(const replacement of ['\uD800','\uDC00','\uFFFF','\uFFFE']){
  expect(replaceSlideMatches(d,hits,replacement)).toBeNull();expect(JSON.stringify(d)).toBe(before);
 }
 expect(replaceSlideMatches(d,hits,'😀')).toBe(2);
 expect(el.paras![0].runs.map(r=>r.t).join('')).toBe('😀 😀');
});
