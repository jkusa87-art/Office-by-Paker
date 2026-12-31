import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
const mount=async(wb:ReturnType<typeof newWorkbook>)=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem(draft,JSON.stringify({wb}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const grid=root.querySelector<HTMLElement>('#gridwrap')!;
 const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
 const key=(key:string,ctrlKey=false)=>grid.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,bubbles:true,cancelable:true}));
 const paste=(text:string)=>grid.dispatchEvent(Object.assign(new Event('paste',{cancelable:true}),{clipboardData:{getData:(type:string)=>type==='text/plain'?text:''}}));
 const menu=(r:number,c:number,name:string)=>{
   root.querySelector<HTMLElement>('td.c[data-r="'+r+'"][data-c="'+c+'"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
   const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent?.trim()===name);
   expect(button).toBeTruthy();button!.click();
 };
 return {root,grid,read,key,paste,menu};
};

it('context paste parses quoted multiline TSV and ragged rows, and values-only keeps literal formulas and formatting',async()=>{
 const wb=newWorkbook();wb.sheets[0].cells={'3,0':{v:1,s:{b:true},note:'old'}};
 const {menu,read}=await mount(wb);
 let clipboard='"A\tB\nC ""D"""\t12,34\r\nX\tY\tZ\r\n';
 const desc=Object.getOwnPropertyDescriptor(navigator,'clipboard');
 Object.defineProperty(navigator,'clipboard',{configurable:true,value:{readText:async()=>clipboard}});
 try{
   menu(0,0,'Wklej');
   await vi.waitFor(()=>expect(read().cells['1,2']?.v).toBe('Z'));
   expect(read().cells['0,0']?.v).toBe('A\tB\nC "D"');
   expect(read().cells['0,1']?.v).toBe(12.34);
   clipboard='=1+2\t25%';
   menu(3,0,'Wklej tylko wartości');
   await vi.waitFor(()=>expect(read().cells['3,1']?.v).toBe(.25));
   expect(read().cells['3,0']).toEqual({v:'=1+2',s:{b:true},note:'old'});
   expect(read().cells['3,1']).toEqual({v:.25});
 }finally{if(desc)Object.defineProperty(navigator,'clipboard',desc);else Reflect.deleteProperty(navigator,'clipboard');}
});

it('context paste beyond the sheet boundary does not overwrite existing cells',async()=>{
 const wb=newWorkbook();wb.sheets[0].cells={'0,1':{v:'old'}};
 const {menu,read}=await mount(wb);
 const desc=Object.getOwnPropertyDescriptor(navigator,'clipboard');
 const readText=vi.fn(async()=>Array(16384).fill('X').join('\t'));
 Object.defineProperty(navigator,'clipboard',{configurable:true,value:{readText}});
 try{
   menu(0,1,'Wklej');
   await vi.waitFor(()=>expect(readText).toHaveBeenCalledOnce());
   await vi.waitFor(()=>expect(document.body.textContent).toContain('dozwolonym zakresie'));
   expect(read().cells['0,1']?.v).toBe('old');
   expect(read().cells['0,2']).toBeUndefined();
 }finally{if(desc)Object.defineProperty(navigator,'clipboard',desc);else Reflect.deleteProperty(navigator,'clipboard');}
});

it('keyboard paste rejects full transaction if one destination has invalid data or a merged cell',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{v:7},'0,1':{v:8},'2,0':{v:4}};
 sh.dv=[{r1:0,c1:1,r2:0,c2:1,kind:'whole',min:0,max:10}];
 sh.merges=[{r1:2,c1:0,r2:2,c2:1}];
 const {paste,key,read}=await mount(wb);
 paste('3\t12');expect(read().cells['0,0']?.v).toBe(7);expect(read().cells['0,1']?.v).toBe(8);
 paste('3\t=12');expect(read().cells['0,0']?.v).toBe(7);
 paste('3\t9');expect(read().cells['0,0']?.v).toBe(3);expect(read().cells['0,1']?.v).toBe(9);
 key('z',true);expect(read().cells['0,0']?.v).toBe(7);
 key('Home');key('ArrowDown');key('ArrowDown');paste('6\t7');expect(read().cells['2,0']?.v).toBe(4);
 expect(read().cells['2,1']).toBeUndefined();
});
