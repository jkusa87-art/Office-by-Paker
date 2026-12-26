import {afterEach,beforeEach,expect,it,vi} from 'vitest';
import {mountSheets} from '../src/sheets/sheetapp';
import {newWorkbook} from '../src/sheets/model';
const key='obp.sheets.draft.v1';
const read=()=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(key)!);};
const click=(main:HTMLElement,id:string)=>main.querySelector<HTMLButtonElement>('#'+id)!.click();
const menu=(main:HTMLElement,name:string,label:string)=>{
 const trigger=[...main.querySelectorAll<HTMLButtonElement>('[data-m]')].find(x=>x.textContent===name)!;
 trigger.click();
 const action=[...document.querySelectorAll<HTMLButtonElement>('.menupop button')].find(x=>x.querySelector('span')?.textContent===label)!;
 action.click();
};
beforeEach(()=>{vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));vi.stubGlobal('confirm',()=>true);});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function mount(wb=newWorkbook(),sel={ar:0,ac:0,fr:0,fc:0}){
 localStorage.setItem(key,JSON.stringify({wb,sel}));
 const main=document.body.appendChild(document.createElement('main'));await mountSheets(main,null);return main;
}
it('088 formatting covers the entire allowed range and refuses an excessive one atomically',async()=>{
 const main=await mount(newWorkbook(),{ar:0,ac:0,fr:20001,fc:0});
 click(main,'bold');
 const d=read();expect(d.wb.sheets[0].cells['20001,0'].s.b).toBe(true);
 window.dispatchEvent(new Event('paker:leave'));main.remove();
 const next=await mount(newWorkbook(),{ar:0,ac:0,fr:50000,fc:2});
 click(next,'bold');expect(next.textContent).toContain('100 000');
 expect(Object.keys(read().wb.sheets[0].cells)).toHaveLength(0);
});
it('089 double-click leaves the format painter enabled for repeated targets',async()=>{
 const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:'A',s:{b:true}};
 const main=await mount(wb);
 const p=main.querySelector<HTMLButtonElement>('#painter')!;
 p.click();p.click();p.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 expect(p.classList.contains('on')).toBe(true);
 for(const c of [1,2]){
  main.querySelector<HTMLElement>('td[data-r="0"][data-c="'+c+'"]')!.dispatchEvent(new MouseEvent('mousedown',{button:0,bubbles:true,cancelable:true}));
  document.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
  await new Promise(r=>setTimeout(r,0));
  expect(read().wb.sheets[0].cells['0,'+c].s.b).toBe(true);
 }
 expect(p.classList.contains('on')).toBe(true);
});
it('090 formula bar treats quoted percent as literal and avoids infinite percent text',async()=>{
 const wb=newWorkbook();wb.sheets[0].cells={'0,0':{v:12,s:{fmt:'0"%"'}},'0,1':{v:1e308,s:{fmt:'0%'}}};
 const main=await mount(wb);
 const fx=main.querySelector<HTMLInputElement>('#fx')!;
 expect(fx.value).toBe('12');
 main.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowRight',bubbles:true}));
 expect(fx.value).toBe('1e+308');
});
it('091 column autofit measures data beyond row 5000',async()=>{
 vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockReturnValue({font:'',measureText:(t:string)=>({width:t.length*10})} as any);
 const wb=newWorkbook();wb.sheets[0].cells['6000,0']={v:'a'.repeat(30)};
 const main=await mount(wb);
 main.querySelector('[data-rz="0"]')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 expect(read().wb.sheets[0].colW[0]).toBe(314);
});
it('092 a delayed spreadsheet image decode cannot insert into another sheet',async()=>{
 const main=await mount();
 let picker!:HTMLInputElement;
 vi.spyOn(HTMLInputElement.prototype,'click').mockImplementation(function(this:HTMLInputElement){if(this.type==='file')picker=this;});
 class Reader {result='data:image/png;base64,AAAA';onload?:()=>void;readAsDataURL(){this.onload?.();}}
 let image!:Picture;
 class Picture {naturalWidth=100;naturalHeight=50;onload?:()=>void;constructor(){image=this;}}
 vi.stubGlobal('FileReader',Reader);vi.stubGlobal('Image',Picture);
 menu(main,'Wstaw','Obraz…');
 Object.defineProperty(picker,'files',{value:[new File(['a'],'a.png',{type:'image/png'})]});
 picker.dispatchEvent(new Event('change'));
 click(main,'addsheet');image.onload?.();
 expect(read().wb.sheets.every((sh:{images?:unknown[]})=>!sh.images?.length)).toBe(true);
});
it('093 Enter during IME composition does not commit the formula bar',async()=>{
 const main=await mount(),fx=main.querySelector<HTMLInputElement>('#fx')!;
 fx.focus();fx.value='日本';fx.dispatchEvent(new Event('input'));
 const e=new KeyboardEvent('keydown',{key:'Enter',isComposing:true,bubbles:true,cancelable:true});
 fx.dispatchEvent(e);expect(e.defaultPrevented).toBe(false);
 expect(read().pending.text).toBe('日本');
 fx.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
 expect(read().wb.sheets[0].cells['0,0'].v).toBe('日本');
});
it('094 formatting dialog cannot apply to a changed selection',async()=>{
 const main=await mount();click(main,'fmtcells');
 const form=main.querySelector<HTMLFormElement>('.cell-format')!;
 form.querySelector<HTMLInputElement>('#fc-size')!.value='20';
 main.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowRight',bubbles:true}));
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 expect(Object.keys(read().wb.sheets[0].cells)).toHaveLength(0);
});
