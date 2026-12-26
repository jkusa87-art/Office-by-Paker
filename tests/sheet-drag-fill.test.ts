import { afterEach, expect, it, vi } from 'vitest';
import { planDragFill } from '../src/sheets/fill';
import { newWorkbook, type Sheet } from '../src/sheets/model';
import { mountSheets } from '../src/sheets/sheetapp';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
const src={r1:0,c1:0,r2:1,c2:1};

it('plans numeric series and shifted formulas without mutating cells',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  sh.cells={'0,0':{v:2,s:{b:true}},'1,0':{v:5},'0,1':{f:'C1+$D$1'},'1,1':{f:'C2+$D$1'}};
  const before=JSON.stringify(wb);
  const p=planDragFill(wb,0,src,3,1);
  expect(p.ok).toBe(true);
  if(p.ok){
    expect(p.writes.map(w=>[w.r,w.c,w.cell?.v,w.cell?.f])).toEqual([[2,0,8,undefined],[3,0,11,undefined],[2,1,undefined,'C3+$D$1'],[3,1,undefined,'C4+$D$1']]);
    expect(p.writes[0].cell?.s).toEqual({b:true});
  }
  expect(JSON.stringify(wb)).toBe(before);
  sh.cells={'0,0':{v:'Item007'}};
  const right=planDragFill(wb,0,{r1:0,c1:0,r2:0,c2:0},0,2);
  expect(right.ok&&right.writes.map(w=>w.cell?.v)).toEqual(['Item008','Item009']);
});

it('rejects invalid, large, protected, merged or spilled drag ranges',()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  sh.cells={'0,0':{v:1},'1,0':{v:2}};
  expect(planDragFill(wb,0,src,3,2).ok).toBe(false);
  expect(planDragFill(wb,0,src,60000,1).ok).toBe(false);
  sh.protect=true;expect(planDragFill(wb,0,src,3,1).ok).toBe(false);delete sh.protect;
  sh.merges=[{r1:3,c1:0,r2:3,c2:1}];
  expect(planDragFill(wb,0,src,3,1).ok).toBe(false);sh.merges=[];
  sh.cells['2,0']={f:'SEQUENCE(2,1)'};
  const before=JSON.stringify(wb);
  expect(planDragFill(wb,0,src,3,1).ok).toBe(false);
  expect(JSON.stringify(wb)).toBe(before);
});

it('validates all new values and formula results before writing a drag series',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  sh.cells={'0,0':{v:2},'1,0':{v:5},'0,1':{f:'C1'},'1,1':{f:'C2'},'2,2':{v:8},'3,2':{v:12}};
  sh.dv=[{r1:3,c1:1,r2:3,c2:1,kind:'whole',min:0,max:10}];
  const before=JSON.stringify(wb);
  expect(planDragFill(wb,0,src,3,1).ok).toBe(false);
  expect(JSON.stringify(wb)).toBe(before);
  sh.cells['3,2']={v:9};expect(planDragFill(wb,0,src,3,1).ok).toBe(true);
  sh.dv.push({r1:3,c1:0,r2:3,c2:0,kind:'whole',min:0,max:10});
  expect(planDragFill(wb,0,src,3,1).ok).toBe(false);
});

it('drag handle refuses invalid series then performs a valid series as one undoable edit',async()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const wb=newWorkbook(),sh=wb.sheets[0];
  sh.cells={'0,0':{v:2},'1,0':{v:5},'2,0':{v:99},'3,0':{v:88}};
  sh.dv=[{r1:3,c1:0,r2:3,c2:0,kind:'whole',min:0,max:10}];
  localStorage.setItem(draft,JSON.stringify({wb,sel:{ar:0,ac:0,fr:1,fc:0}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
  const grid=root.querySelector<HTMLElement>('#gridwrap')!;
  const cell=(r:number)=>root.querySelector<HTMLElement>('td.c[data-r="'+r+'"][data-c="0"]')!;
  let target=3;
  const desc=Object.getOwnPropertyDescriptor(document,'elementFromPoint');
  Object.defineProperty(document,'elementFromPoint',{configurable:true,value:()=>cell(target)});
  const drag=(r:number)=>{
    target=r;
    cell(1).dispatchEvent(new MouseEvent('mousedown',{button:0,buttons:1,clientX:0,clientY:0,bubbles:true,cancelable:true}));
    document.dispatchEvent(new MouseEvent('mousemove',{buttons:1,bubbles:true}));
    document.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
  };
  const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
  try{
    drag(3);
    expect(read().cells['2,0']?.v).toBe(99);
    expect(read().cells['3,0']?.v).toBe(88);
    expect(cell(1).classList.contains('fh')).toBe(true);
    drag(2);
    expect(read().cells['2,0']?.v).toBe(8);
    grid.dispatchEvent(new KeyboardEvent('keydown',{key:'z',ctrlKey:true,bubbles:true,cancelable:true}));
    expect(read().cells['2,0']?.v).toBe(99);
  }finally{if(desc)Object.defineProperty(document,'elementFromPoint',desc);else Reflect.deleteProperty(document,'elementFromPoint');}
});
