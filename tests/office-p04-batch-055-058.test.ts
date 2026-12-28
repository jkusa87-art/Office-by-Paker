import {afterEach,expect,it,vi} from 'vitest';
import {newWorkbook,newSheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';

const draft='obp.sheets.draft.v1';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem(draft);vi.unstubAllGlobals();});
async function setup(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const wb=newWorkbook();wb.sheets[0].cells={'0,0':{v:'Grupa'},'0,1':{v:'Kwota'},'1,0':{v:'A'},'1,1':{v:7}};
  wb.sheets.push(newSheet('przestawna1'));
  wb.names=[{name:'Stawka',ref:'A1'}];
  localStorage.setItem(draft,JSON.stringify({wb,sel:{ar:0,ac:0,fr:1,fc:1}}));
  const root=document.body.appendChild(document.createElement('main'));await mountSheets(root,null);
  const read=()=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb as typeof wb;};
  const click=(q:string)=>root.querySelector<HTMLButtonElement>(q)!.click();
  const names=()=>{
    Array.from(root.querySelectorAll<HTMLButtonElement>('.menubar button')).find(b=>b.textContent?.trim()==='Dane')!.click();
    Array.from(document.querySelectorAll<HTMLButtonElement>('.menupop button')).find(b=>b.querySelector('span')?.textContent==='Nazwane zakresy…')!.click();
    const form=root.querySelector<HTMLFormElement>('.modal')!;
    return {form,submit:(name:string,ref:string,remove=false)=>{
      form.querySelector<HTMLInputElement>('[name=f1]')!.value=name;
      form.querySelector<HTMLInputElement>('[name=f2]')!.value=ref;
      if(remove)form.querySelector<HTMLSelectElement>('[name=f0]')!.value='Usuń';
      form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    }};
  };
  const submitPivot=()=>root.querySelector<HTMLFormElement>('.modal')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  const undo=()=>root.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key:'z',ctrlKey:true,bubbles:true,cancelable:true}));
  return {root,read,click,names,submitPivot,undo};
}
it('P04-055 stale named-range dialog cannot modify a different active sheet or workbook',async()=>{
  const {names,click,read,root}=await setup();
  const d=names();click('.tab[data-i="1"]');d.submit('Nowa','A1');
  await vi.waitFor(()=>expect(root.textContent).toContain('edycja nazwy anulowana'));
  expect(read().names).toEqual([{name:'Stawka',ref:'A1'}]);
});
it('P04-056 unchanged names and removal of missing names do not consume undo history',async()=>{
  const {names,read,root,click,undo}=await setup();
  click('#addsheet');expect(read().sheets).toHaveLength(3);
  const submit=async(name:string,ref:string,remove=false)=>{
    names().submit(name,ref,remove);
    await vi.waitFor(()=>expect(root.querySelector('.modal')).toBeNull());
    await Promise.resolve();
  };
  await submit('Stawka','A1');await submit('Brak','A1',true);
  undo();expect(read().sheets).toHaveLength(2);
  expect(read().names).toEqual([{name:'Stawka',ref:'A1'}]);
});
it('P04-057 pivot opened on one sheet refuses to read another sheet or changed source',async()=>{
  const {click,submitPivot,read,root}=await setup();
  click('#pivotbtn');click('.tab[data-i="1"]');submitPivot();
  expect(root.querySelector('.modal')).toBeNull();expect(read().sheets).toHaveLength(2);
});
it('P04-058 pivot chooses a unique sheet name ignoring case, and creation is undoable',async()=>{
  const {click,submitPivot,read,undo}=await setup();
  click('#pivotbtn');submitPivot();
  expect(read().sheets.map(s=>s.name)).toEqual(['Arkusz1','przestawna1','Przestawna2']);
  undo();expect(read().sheets).toHaveLength(2);
});
