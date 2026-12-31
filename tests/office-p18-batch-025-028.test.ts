import {it,expect} from 'vitest';
import {paragraphsToTable,tableToParagraphs,simpleGrid} from '../src/writer/tableOperationsModel';
import type {PMNode} from '../src/io/util';
import {buildPivot,buildPivotTable,pivotCategories,pivotCategoryKey} from '../src/sheets/pivot';
import {mountPivotConfigurator} from '../src/sheets/pivotConfig';
it('P18-025: explicit literal semicolon/comma table conversion retains marks, blank cells and original delimiter choice',()=>{
 const p:PMNode={type:'paragraph',attrs:{textAlign:'center'},content:[{type:'text',text:'A;;B',marks:[{type:'bold'}]}]};
 const table=paragraphsToTable([p],';')!,grid=simpleGrid(table)!;
 expect(grid[0]).toHaveLength(3);expect(grid[0][1].content![0].content).toEqual([]);
 const back=tableToParagraphs(table,';')![0];
 expect(back.attrs).toEqual(p.attrs);expect(back.content!.map(n=>n.text).join('')).toBe('A;;B');
 expect(back.content![0].marks).toEqual([{type:'bold'}]);
 const comma=paragraphsToTable([{type:'paragraph',content:[{type:'text',text:'A,B'}]}],',')!;
 expect(simpleGrid(comma)![0]).toHaveLength(2);
 expect(tableToParagraphs(paragraphsToTable([{type:'paragraph',content:[{type:'text',text:'A;B\tC'}]}])!,';')).toBeNull();
 expect(paragraphsToTable([{type:'paragraph',content:[{type:'text',text:'A;B;C'+';'.repeat(100)}]}],';')).toBeNull();
});
it('P18-026: signed decimal pivot categories sort by actual numbers in legacy, hierarchical layout and filters',()=>{
 const data:unknown[][]=[['G','V'],[1.2,1],[-1.1,2],[-1.2,3],[1.1,4],[0,5]];
 const asc=['-1.2','-1.1','0','1.1','1.2'];
 expect(buildPivot(data,{rowField:0,colField:null,valField:1,fn:'sum'}).slice(1,-1).map(r=>r[0])).toEqual(asc);
 const spec={rows:[{field:0,order:'desc' as const}],columns:[],measures:[{field:1,fn:'sum' as const}]};
 expect(buildPivotTable(data,spec).matrix.slice(1,-1).map(r=>r[0])).toEqual([...asc].reverse());
 expect(pivotCategories(data,0).map(x=>x.key)).toEqual([-1.2,-1.1,0,1.1,1.2].map(pivotCategoryKey));
 expect(pivotCategories([['G'],['1'],[1]],0).map(x=>x.key)).toEqual(['n:1','s:1']);
});
it('P18-027: new pivot dimensions and filters select unused fields instead of creating duplicates by default',()=>{
 const host=document.body.appendChild(document.createElement('div'));
 try{
 const ui=mountPivotConfigurator(host,[['A','B','C'],[1,2,3]]);
 const click=(label:string)=>host.querySelector<HTMLButtonElement>('button[aria-label="'+label+'"]')!.click();
 const first=host.querySelector<HTMLSelectElement>('select[aria-label="Pole Wiersze"]')!;
 first.value='1';
 click('Dodaj pole Kolumny');click('Dodaj pole Wiersze');click('Dodaj pole Wiersze');
 expect(ui.getSpec().rows.map(d=>d.field)).toEqual([1,2]);expect(ui.getSpec().columns.map(d=>d.field)).toEqual([0]);
 click('Dodaj filtr');host.querySelector<HTMLSelectElement>('select[aria-label="Pole filtru"]')!.value='1';
 click('Dodaj filtr');expect(ui.getSpec().filters!.map(f=>f.field)).toEqual([1,0]);
 }finally{host.remove();}
});
it('P18-028: keyboard focus stays on the moved pivot field control after reordering',()=>{
 const host=document.body.appendChild(document.createElement('div'));
 try{
 const ui=mountPivotConfigurator(host,[['A','B','C'],[1,2,3]]);
 host.querySelector<HTMLButtonElement>('button[aria-label="Dodaj pole Wiersze"]')!.click();
 const moves=host.querySelectorAll<HTMLButtonElement>('button[aria-label="Przesuń pole Wiersze wyżej"]');
 moves[1].focus();moves[1].click();
 expect(ui.getSpec().rows.map(x=>x.field)).toEqual([1,0]);expect(document.activeElement).toBe(moves[1]);
 }finally{host.remove();}
});
