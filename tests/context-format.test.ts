import {it,expect,vi,afterEach} from 'vitest';
import {mountSheets} from '../src/sheets/sheetapp';
import {showCtxMenu} from '../src/ctxpopup';

afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren(); localStorage.clear(); vi.unstubAllGlobals();
});
const cell=(r:number,c:number)=>document.querySelector<HTMLElement>(`td.c[data-r="${r}"][data-c="${c}"]`)!;
const mouse=(r:number,c:number,type:string,button=0)=>cell(r,c).dispatchEvent(new MouseEvent(type,{bubbles:true,cancelable:true,buttons:type==="mousemove"?1:0,button}));
async function open(r=10,c=4) {
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  await mountSheets(document.body.appendChild(document.createElement('main')),null);
  Object.defineProperty(document,'elementFromPoint',{configurable:true,value:()=>cell(13,5)});
  mouse(3,2,'mousedown'); mouse(13,5,'mouseover'); mouse(13,5,'mousemove'); mouse(13,5,'mouseup');
  Reflect.deleteProperty(document,'elementFromPoint');
  const address=document.querySelector<HTMLInputElement>('#cellname')!;
  expect(address.value).toBe('C4:F14');
  mouse(r,c,'mousedown',2); mouse(r,c,'contextmenu',2); mouse(r,c,'mouseup',2);
  return address;
}
it('preserves C4:F14 on a right click in E11 and formats all 44 cells',async()=>{
  expect((await open()).value).toBe('C4:F14');
  const buttons=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button'));
  expect(buttons.every(b=>b.querySelector('svg[aria-hidden=true]'))).toBe(true);
  buttons.find(b=>b.textContent?.startsWith('Formatuj'))!.click();
  document.querySelector<HTMLButtonElement>('[data-border=all]')!.click();
  const color=document.querySelector<HTMLSelectElement>('#fc-bc')!;
  color.value='#c00000'; color.dispatchEvent(new Event('change'));
  expect(document.querySelector('.border-preview path:last-child')?.getAttribute('stroke')).toBe('#c00000');
  document.querySelector<HTMLButtonElement>('.modal .primary')!.click();
  window.dispatchEvent(new Event('pagehide'));
  const cells=JSON.parse(localStorage.getItem('obp.sheets.draft.v1')!).wb.sheets[0].cells;
  expect(Object.keys(cells)).toHaveLength(44);
  for(const entry of Object.values<any>(cells)) expect(entry.s).toMatchObject({bd:'tblr',bc:'#c00000'});
});
it('moves to a single cell outside the range',async()=>{expect((await open(1,1)).value).toBe('B2');});
it('keeps menu labels and actions accessible through the icons',()=>{
  const action=vi.fn(()=>{});
  showCtxMenu(1,1,[['Kopiuj',action],'-',['Usuń wiersz',vi.fn(()=>{})]]);
  document.querySelector('button svg')!.dispatchEvent(new MouseEvent('click',{bubbles:true}));
  expect(action).toHaveBeenCalledOnce();
  expect(document.querySelector('.ctxmenu')).toBeNull();
});
it('replaces an existing grid with a frame without leaving inner lines',async()=>{
  const {cellBorder}=await import('../src/sheets/borders');
  const box={r1:3,c1:2,r2:13,c2:5};
  expect(cellBorder('outer',box,3,2,'tblr')).toBe('tl');
  expect(cellBorder('outer',box,10,4,'tblr')).toBe('');
  expect(cellBorder('outer',box,13,5,'tblr')).toBe('br');
  expect(cellBorder('rows',box,10,4)).toBe('tb');
  expect(cellBorder('cols',box,10,4)).toBe('lr');
  expect(cellBorder('inner',box,3,2)).toBe('br');
  expect(cellBorder('none',box,3,2,'tblr')).toBe('');
});
it('does not apply pending border changes on cancel',async()=>{
  await open();
  document.querySelectorAll<HTMLButtonElement>('.ctxmenu button').forEach(b=>{if(b.textContent?.startsWith('Formatuj')) b.click();});
  document.querySelector<HTMLButtonElement>('[data-border=outer]')!.click();
  document.querySelector<HTMLButtonElement>('.modal [data-x=cancel]')!.click();
  expect(cell(3,2).style.borderTopStyle).toBe('');
  expect(document.querySelector<HTMLInputElement>('#cellname')!.value).toBe('C4:F14');
});
