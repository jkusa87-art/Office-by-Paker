import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,type Sheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function mount(wb:ReturnType<typeof newWorkbook>,sel:{ar:number;ac:number;fr:number;fc:number}){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem(draft,JSON.stringify({wb,sel}));
 const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
 const grid=root.querySelector<HTMLElement>('#gridwrap')!;
 const read=():Sheet=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb.sheets[0];};
 const key=(key:string,ctrlKey=false)=>grid.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey,bubbles:true,cancelable:true}));
 const menu=(label:string)=>{
   const m=Array.from(root.querySelectorAll<HTMLButtonElement>('.menubar button')).find(b=>b.textContent?.trim()==='Dane')!;
   expect(m).toBeTruthy();m.click();
   const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.menupop button')).find(b=>b.querySelector('span')?.textContent===label)!;
   expect(b).toBeTruthy();b.click();
 };
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 return {root,read,key,menu,click};
}

it('keeps distinct rows containing delimiter characters, removes only true duplicates and undoes them',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{v:'a\u0001b'},'0,1':{v:'c'},'1,0':{v:'a'},'1,1':{v:'b\u0001c'},'2,0':{v:'a'},'2,1':{v:'b\u0001c'},'3,0':{v:'next',note:'keep'},'3,1':{v:'row'}};
 const {read,menu,key}=await mount(wb,{ar:0,ac:0,fr:3,fc:1});
 menu('Usuń duplikaty (zaznaczenie)');
 expect(read().cells['1,0']?.v).toBe('a');
 expect(read().cells['2,0']).toEqual({v:'next',note:'keep'});
 expect(read().cells['3,0']).toBeUndefined();
 key('z',true);expect(read().cells['3,0']).toEqual({v:'next',note:'keep'});
});

it('duplicate removal refuses the entire transaction if moved data violates validation',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{v:2},'1,0':{v:2},'2,0':{v:12}};
 sh.dv=[{r1:1,c1:0,r2:1,c2:0,kind:'whole',min:0,max:10}];
 const {read,menu}=await mount(wb,{ar:0,ac:0,fr:2,fc:0});
 menu('Usuń duplikaty (zaznaczenie)');
 expect(read().cells['1,0']?.v).toBe(2);expect(read().cells['2,0']?.v).toBe(12);
});

it('clean text applies no partial changes when a value would violate validation',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells={'0,0':{v:'  hej  ',note:'keep'},'1,0':{v:'a   b'}};
 sh.dv=[{r1:1,c1:0,r2:1,c2:0,kind:'list',items:['a   b']}];
 const {root,read,menu}=await mount(wb,{ar:0,ac:0,fr:1,fc:0});
 menu('Oczyść tekst…');
 root.querySelector<HTMLFormElement>('.modal')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await vi.waitFor(()=>expect(root.textContent).toContain('Dozwolone wartości'));
 expect(read().cells['0,0']).toEqual({v:'  hej  ',note:'keep'});expect(read().cells['1,0']?.v).toBe('a   b');
});
it('clean text preserves notes and style, skips formulas and is one undo operation',async()=>{
 const wb=newWorkbook();wb.sheets[0].cells={'0,0':{v:'  hej  ',note:'keep',s:{b:true}},'1,0':{f:'"  hi  "'}};
 const {root,read,menu,key}=await mount(wb,{ar:0,ac:0,fr:1,fc:0});
 menu('Oczyść tekst…');
 root.querySelector<HTMLSelectElement>('[name=f0]')!.value='WIELKIE';
 root.querySelector<HTMLFormElement>('.modal')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await vi.waitFor(()=>expect(read().cells['0,0']).toEqual({v:'HEJ',note:'keep',s:{b:true}}));
 expect(read().cells['1,0']?.f).toBe('"  hi  "');
 key('z',true);expect(read().cells['0,0']?.v).toBe('  hej  ');
});

it('merge refuses to destroy a second cell value or note',async()=>{
 const wb=newWorkbook();wb.sheets[0].cells={'0,0':{v:'one'},'0,1':{v:'two',note:'keep'}};
 const {read,click}=await mount(wb,{ar:0,ac:0,fr:0,fc:1});
 click('merge');expect(read().merges).toEqual([]);expect(read().cells['0,1']).toEqual({v:'two',note:'keep'});
});
it('merge empty cells and unmerge preserves styles and anchor value',async()=>{
 const wb=newWorkbook();wb.sheets[0].cells={'0,0':{v:'one'},'0,1':{s:{b:true}}};
 const {read,click,key}=await mount(wb,{ar:0,ac:0,fr:0,fc:1});
 click('merge');expect(read().merges).toEqual([{r1:0,r2:0,c1:0,c2:1}]);expect(read().cells['0,1']).toEqual({s:{b:true}});
 click('merge');expect(read().merges).toEqual([]);expect(read().cells['0,0']?.v).toBe('one');
 key('z',true);expect(read().merges).toHaveLength(1);
});

it('autosum checks all calculated destination values before inserting any formula',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];sh.cells={'0,0':{v:2},'1,0':{v:3},'0,1':{v:5},'1,1':{v:6}};
 sh.dv=[{r1:2,c1:1,r2:2,c2:1,kind:'whole',min:0,max:10}];
 const {read,click}=await mount(wb,{ar:0,ac:0,fr:1,fc:1});
 click('sum');expect(read().cells['2,0']).toBeUndefined();expect(read().cells['2,1']).toBeUndefined();
});
it('autosum with valid destination keeps notes and style and can be undone',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];sh.cells={'0,0':{v:2},'1,0':{v:3},'2,0':{note:'sum',s:{b:true}}};
 sh.dv=[{r1:2,c1:0,r2:2,c2:0,kind:'whole',min:0,max:10}];
 const {read,click,key}=await mount(wb,{ar:0,ac:0,fr:1,fc:0});
 click('sum');expect(read().cells['2,0']).toEqual({f:'SUM(A1:A2)',note:'sum',s:{b:true}});
 key('z',true);expect(read().cells['2,0']).toEqual({note:'sum',s:{b:true}});
});
