import {expect,it,vi,afterEach} from 'vitest';
import {MAX_COLS, newWorkbook, newSheet, parseInput} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {selectionStats,dataRowSet} from '../src/sheets/selectionStats';
import {buildPivot} from '../src/sheets/pivot';
import {mergeSheets} from '../src/sheets/merge';
import {mountSheets} from '../src/sheets/sheetapp';

it('051 computes full selection statistics including distant and spilled cells',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{f:'SEQUENCE(2,2)'},'6000,0':{v:10},'6000,1':{v:'tekst'},'9999,3':{v:100}};
 const stats=selectionStats(sh,new Evaluator(wb),0,{r1:0,c1:0,r2:7000,c2:1});
 expect(stats).toMatchObject({n:5,sum:20,count:6});expect(stats.mean).toBeCloseTo(4);
});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem('obp.sheets.draft.v1');vi.unstubAllGlobals();});
it('052 renders chart values spilled from a formula into otherwise empty cells',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{v:'Name'},'0,1':{v:'Value'},'1,0':{v:'A'},'2,0':{v:'B'},'1,1':{f:'SEQUENCE(2,1)'}};
 sh.charts=[{id:'one',type:'pie',title:'Data',r1:0,c1:0,r2:2,c2:1,x:300,y:40,w:440,h:300}];
 localStorage.setItem('obp.sheets.draft.v1',JSON.stringify({wb}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 expect(root.querySelector('#charts')?.textContent).toContain('B (67%)');
});
it('053 indexes filter rows once, including array results but not style-only cells',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{f:'SEQUENCE(3,1)'},'4,0':{s:{b:true}},'8,1':{v:0}};
 expect([...dataRowSet(sh,new Evaluator(wb),0)].sort((a,b)=>a-b)).toEqual([0,1,2,8]);
});
it('054 rejects a pivot output wider than the editable grid',()=>{
 const rows=[['Row','Col','Val'],...Array.from({length:MAX_COLS-1},(_,i)=>['A',String(i),1])];
 expect(()=>buildPivot(rows,{rowField:0,colField:1,valField:2,fn:'sum'})).toThrow(/granice edytora/);
 expect(buildPivot(rows.slice(0,-1),{rowField:0,colField:1,valField:2,fn:'sum'})[0]).toHaveLength(MAX_COLS);
});
it('055 rejects merged files whose output columns cannot be edited',()=>{
 const sh=newSheet('Source');sh.cells['0,'+(MAX_COLS-1)]={v:'last'};
 expect(()=>mergeSheets([{name:'file',sheet:sh}])).toThrow(/kolumn/);
 expect(sh.cells['0,'+(MAX_COLS-1)].v).toBe('last');
});
it('056 percentage input scales before overflow and preserves unrepresentable input as text',()=>{
 const valid='1'+'0'.repeat(309)+'%';
 expect(parseInput(valid)?.v).toBe(1e307);
 const invalid='1'+'0'.repeat(311)+'%';
 expect(parseInput(invalid)?.v).toBe(invalid);
 expect(parseInput('12,5%')?.v).toBe(0.125);
});
