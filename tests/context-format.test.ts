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
  expect(document.querySelector<HTMLElement>('#fc-bd')!.style.getPropertyValue('--edge-color')).toBe('#c00000');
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
  expect(cellBorder({t:true,b:true,l:true,r:true,h:false,v:false},box,3,2,'tblr')).toBe('tl');
  expect(cellBorder({t:true,b:true,l:true,r:true,h:false,v:false},box,10,4,'tblr')).toBe('');
  expect(cellBorder({t:true,b:true,l:true,r:true,h:false,v:false},box,13,5,'tblr')).toBe('br');
  expect(cellBorder({h:true},box,10,4)).toBe('tb');
  expect(cellBorder({v:true},box,10,4)).toBe('lr');
  expect(cellBorder({h:true,v:true},box,3,2)).toBe('br');
  expect(cellBorder({t:false,b:false,l:false,r:false,h:false,v:false},box,3,2,'tblr')).toBe('');
});
it('does not apply pending border changes on cancel',async()=>{
  await open();
  document.querySelectorAll<HTMLButtonElement>('.ctxmenu button').forEach(b=>{if(b.textContent?.startsWith('Formatuj')) b.click();});
  document.querySelector<HTMLButtonElement>('[data-border=outer]')!.click();
  document.querySelector<HTMLButtonElement>('.modal [data-x=cancel]')!.click();
  expect(cell(3,2).style.borderTopStyle).toBe('');
  expect(document.querySelector<HTMLInputElement>('#cellname')!.value).toBe('C4:F14');
});
it('changes individual edges and restores them on reopening',async()=>{
  await open();
  const click=(selector:string)=>document.querySelector<HTMLButtonElement>(selector)!.click();
  const press=(edge:string)=>click('[data-edge='+edge+']');
  const state=(edge:string)=>document.querySelector('[data-edge='+edge+']')!.getAttribute('aria-pressed');
  click('#fmtcells');
  expect(document.querySelectorAll('.border-square button')).toHaveLength(6);
  press('l'); press('b'); press('h'); press('r'); press('r');
  click('.cell-format .primary');
  expect(cell(3,2).style.borderLeftStyle).toBe('solid');
  expect(cell(10,4).style.borderTopStyle).toBe('solid');
  expect(cell(13,5).style.borderBottomStyle).toBe('solid');
  expect(cell(13,5).style.borderRightStyle).toBe('');
  click('#fmtcells');
  expect(['t','b','l','r','h','v'].map(state)).toEqual(['false','true','true','false','true','false']);
  press('h'); click('.cell-format .primary');
  expect(cell(10,4).style.borderTopStyle).toBe('');
  expect(cell(3,2).style.borderLeftStyle).toBe('solid');
  expect(cell(13,5).style.borderBottomStyle).toBe('solid');
});
it('omits inner lines when formatting one cell',async()=>{
  await open(1,1);
  document.querySelector<HTMLButtonElement>('#fmtcells')!.click();
  expect(document.querySelectorAll('.border-square button')).toHaveLength(4);
  expect(document.querySelector('[data-edge=h],[data-edge=v]')).toBeNull();
});
it('preserves partially formatted edges when toggling another line',async()=>{
  const {mountBorders,cellBorder}=await import('../src/sheets/borders');
  const {newSheet}=await import('../src/sheets/model');
  const sh=newSheet('Data'); sh.cells['0,0']={s:{bd:'tb'}};
  const bg=document.createElement('div');
  bg.innerHTML='<div id="fc-bd"></div><span id="fc-caption"></span><select id="fc-bc"></select><select id="fc-bw"></select>';
  const box={r1:0,c1:0,r2:1,c2:1};
  const changes=mountBorders(bg,{},box,sh);
  expect(bg.querySelector('[data-edge=t]')!.getAttribute('aria-pressed')).toBe('mixed');
  bg.querySelector<HTMLButtonElement>('[data-edge=l]')!.click();
  expect(cellBorder(changes()!,box,0,0,'tb')).toBe('tbl');
  expect(cellBorder(changes()!,box,0,1)).toBe('');
});
