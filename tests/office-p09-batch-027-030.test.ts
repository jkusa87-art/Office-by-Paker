import {it,expect,vi} from 'vitest';
import {condMatch,sparkSvg,type CondRule} from '../src/sheets/rules';
import {newWorkbook} from '../src/sheets/model';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {refTargets} from '../src/writer/fields';
import {rasterizeChart} from '../src/slides/chartPreview';

it('P09-027: blank conditional rules match ordinary spaces consistently after XLSX/ODS roundtrip',async()=>{
  const wb=newWorkbook(),rect={r1:0,c1:0,r2:4,c2:0};
  const empty:CondRule={...rect,op:'empty',bg:'#ffff00'},notempty:CondRule={...rect,op:'notempty',b:true};
  wb.sheets[0].cf=[empty,notempty];
  for(const copy of [wb,await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
    const [a,b]=copy.sheets[0].cf!;
    for(const v of [null,'','   ']){expect(condMatch(a,v)).toBe(true);expect(condMatch(b,v)).toBe(false);}
    for(const v of [0,false,'a','\t','\u00a0']){expect(condMatch(a,v)).toBe(false);expect(condMatch(b,v)).toBe(true);}
  }
});
it('P09-028: sparklines leave actual gaps and isolated points remain visible',()=>{
  const svg=sparkSvg([1,2,null,3,null,4,5],'line','#123456');
  const doc=new DOMParser().parseFromString(svg,'image/svg+xml');
  const lines=Array.from(doc.querySelectorAll('polyline'));
  expect(lines).toHaveLength(2);expect(lines.every(x=>x.getAttribute('points')?.split(' ').length===2)).toBe(true);
  expect(doc.querySelector('circle')?.getAttribute('cx')).toBe('50.0');
  expect(sparkSvg([null,1,null,3,null],'line','#123456').match(/<circle/g)).toHaveLength(2);
  expect(sparkSvg([1,2,3],'line','#123456').match(/<polyline/g)).toHaveLength(1);
});
it('P09-029: reference picker excludes deleted heading text and deleted caption sequence fields',()=>{
  const ed=new Editor({extensions:createExtensions(),content:{type:'doc',content:[
    {type:'heading',attrs:{level:1},content:[{type:'text',text:'Stary',marks:[{type:'deletion',attrs:{id:'d'}}]}]},
    {type:'heading',attrs:{level:2},content:[{type:'text',text:'Usunięty ',marks:[{type:'deletion',attrs:{id:'d2'}}]},{type:'text',text:'Aktualny'}]},
    {type:'paragraph',content:[{type:'text',text:'Rysunek '},{type:'seqField',attrs:{label:'Rysunek',n:1},marks:[{type:'deletion',attrs:{id:'d3'}}]}]},
    {type:'paragraph',content:[{type:'text',text:'Tabela '},{type:'seqField',attrs:{label:'Tabela',n:1}},{type:'text',text:' opis'}]}
  ]}});
  try{
    const before=JSON.stringify(ed.getJSON());
    const targets=refTargets(ed.state.doc);
    expect(targets.filter(x=>x.kind==='heading').map(x=>x.title)).toEqual(['Aktualny']);
    expect(targets.filter(x=>x.kind==='caption').map(x=>x.title)).toEqual(['Tabela 1','Tabela 1 opis']);
    expect(JSON.stringify(ed.getJSON())).toBe(before);
  }finally{ed.destroy();}
});
it('P09-030: a browser image decode that never finishes does not hang chart export',async()=>{
  vi.useFakeTimers();
  vi.stubGlobal('Image',class {onload:any;onerror:any;src='';});
  try{
    const result=rasterizeChart({id:'c',type:'chart',x:0,y:0,w:300,h:200,ch:{type:'column',title:'T',cats:['a'],series:[{name:'S',vals:[1]}]}});
    let done=false;void result.then(()=>{done=true;});
    await vi.advanceTimersByTimeAsync(14999);expect(done).toBe(false);
    await vi.advanceTimersByTimeAsync(1);expect(await result).toBeNull();expect(done).toBe(true);
  }finally{vi.unstubAllGlobals();vi.useRealTimers();}
});
