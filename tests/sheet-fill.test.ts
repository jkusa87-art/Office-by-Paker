import { afterEach, expect, it, vi } from 'vitest';
import { planFill } from '../src/sheets/fill';
import { newWorkbook, type Sheet } from '../src/sheets/model';
import { mountSheets } from '../src/sheets/sheetapp';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
const rect={r1:0,c1:0,r2:2,c2:1};

it('plans relative, mixed and absolute references without mutating the workbook',()=>{
 const wb=newWorkbook(), sh=wb.sheets[0];
 sh.cells={'0,0':{f:'C1+$D1+E$1+$F$1',s:{b:true},note:'test'},'0,1':{v:4},'1,0':{v:99}};
 const before=JSON.stringify(wb);
 const p=planFill(wb,0,rect,'down');
 expect(p.ok).toBe(true);
 if(p.ok){
   expect(p.writes[0].cell).toMatchObject({f:'C2+$D2+E$1+$F$1',s:{b:true},note:'test'});
   expect(p.writes[2].cell?.f).toBe('C3+$D3+E$1+$F$1');
 }
 expect(JSON.stringify(wb)).toBe(before);
 const right=planFill(wb,0,{r1:0,c1:0,r2:0,c2:2},'right');
 expect(right.ok && right.writes[1].cell?.f).toBe('E1+$D1+G$1+$F$1');
});

it('blocks protected, merged and spilled ranges without partial mutation',()=>{
 const wb=newWorkbook(), sh=wb.sheets[0];
 sh.cells={'0,0':{v:3}};sh.protect=true;
 expect(planFill(wb,0,rect,'down').ok).toBe(false);delete sh.protect;
 sh.merges=[{r1:1,c1:0,r2:1,c2:1}];
 expect(planFill(wb,0,rect,'down').ok).toBe(false);sh.merges=[];
 sh.cells={'0,0':{v:3},'0,1':{f:'SEQUENCE(3,1)'}};
 expect(planFill(wb,0,rect,'down').ok).toBe(false);
 sh.cells={'0,0':{f:'SEQUENCE(3,1)'}};
 expect(planFill(wb,0,{r1:1,c1:0,r2:2,c2:0},'down').ok).toBe(false);
});

it('rejects invalid destination values atomically, including formula results',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{v:3},'0,1':{f:'C1'},'1,0':{v:8},'1,2':{v:12}};
 sh.dv=[{r1:1,c1:1,r2:1,c2:1,kind:'whole',min:0,max:10}];
 const before=JSON.stringify(wb);
 const p=planFill(wb,0,rect,'down');
 expect(p.ok).toBe(false);expect(JSON.stringify(wb)).toBe(before);
 sh.cells['1,2']={v:5};expect(planFill(wb,0,rect,'down').ok).toBe(true);
 sh.cells['0,1']={v:'=literal'};expect(planFill(wb,0,rect,'down').ok).toBe(false);
});

it('Ctrl+D/Ctrl+R preserve styles and formulas, undo and redo as one operation, and survive XLSX/ODS',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{f:'C1+$D$1',s:{b:true}},'1,0':{v:99}};
 localStorage.setItem(draft,JSON.stringify({wb,sel:{ar:0,ac:0,fr:1,fc:0}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const grid=root.querySelector<HTMLElement>('#gridwrap')!;
 const press=(key:string,ctrlKey=false,shiftKey=false)=>grid.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,shiftKey,bubbles:true,cancelable:true}));
 const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
 press('d',true);expect(read().cells['1,0']).toMatchObject({f:'C2+$D$1',s:{b:true}});
 press('z',true);expect(read().cells['1,0']).toEqual({v:99});
 press('y',true);expect(read().cells['1,0'].f).toBe('C2+$D$1');
 press('Home');press('ArrowRight',false,true);press('r',true);
 expect(read().cells['0,1']).toMatchObject({f:'D1+$D$1',s:{b:true}});
 const output={sheets:[read()]};
 for(const restored of [await importXlsx(await exportXlsx(output)),await importOds(await exportOds(output))]){
   expect(restored.sheets[0].cells['0,1']).toMatchObject({f:'D1+$D$1',s:{b:true}});
   expect(restored.sheets[0].cells['1,0'].f).toBe('C2+$D$1');
 }
});
