import {afterEach,expect,it,vi} from 'vitest';
import {newSheet,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(sh:Sheet){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  localStorage.setItem(draft,JSON.stringify({wb:{sheets:[sh]}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
  const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
  const start=(axis:'row'|'col')=>root.querySelector<HTMLElement>(axis==='row'?'[data-rrz="0"]':'[data-rz="0"]')!.dispatchEvent(new MouseEvent('mousedown',{bubbles:true,cancelable:true,button:0,buttons:1,clientX:100,clientY:100}));
  const move=(x:number,y:number)=>document.dispatchEvent(new MouseEvent('mousemove',{bubbles:true,buttons:1,clientX:x,clientY:y}));
  const up=()=>document.dispatchEvent(new MouseEvent('mouseup',{bubbles:true,buttons:0}));
  const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
  return {root,read,start,move,up,click};
}
it('column resizing previews geometry without saving unfinished changes and supports undo/redo',async()=>{
  const sh=newSheet('Data');sh.colW={0:100};sh.cells={'0,0':{v:1}};
  const {root,read,start,move,up,click}=await mount(sh);
  start('col');move(160,100);
  expect(root.querySelector<HTMLTableColElement>('#grid colgroup col:nth-child(2)')!.style.width).toBe('160px');
  expect(read().colW[0]).toBe(100);
  up();expect(read().colW[0]).toBe(160);
  click('undo');expect(read().colW[0]).toBe(100);
  click('redo');expect(read().colW[0]).toBe(160);
});
it('row resizing previews height, cancels cleanly on Escape and commits once on mouseup',async()=>{
  const sh=newSheet('Data');sh.cells={'0,0':{v:1}};
  const {root,read,start,move,up,click}=await mount(sh);
  start('row');move(100,140);
  expect(root.querySelector<HTMLElement>('#grid th[data-rh="0"]')!.parentElement!.style.height).toBe('64px');
  expect(read().rowH).toBeUndefined();
  window.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
  expect(root.querySelector<HTMLElement>('#grid th[data-rh="0"]')!.parentElement!.style.height).toBe('24px');
  up();expect(read().rowH).toBeUndefined();
  start('row');move(100,120);up();expect(read().rowH).toEqual({0:44});
  click('undo');expect(read().rowH).toBeUndefined();
  click('redo');expect(read().rowH).toEqual({0:44});
});
it('protected sheet cannot change row height or column width by dragging',async()=>{
  const sh=newSheet('Data');sh.protect=true;sh.colW={0:100};sh.rowH={0:24};
  const {read,start,move,up}=await mount(sh);
  start('col');move(160,100);up();start('row');move(100,160);up();
  expect(read().colW).toEqual(sh.colW);expect(read().rowH).toEqual(sh.rowH);
});
