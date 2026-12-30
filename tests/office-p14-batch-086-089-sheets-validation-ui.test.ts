import {expect,it,vi} from 'vitest';
import {newWorkbook,newSheet} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';

const key='obp.sheets.draft.v1';
it('P14-086/088/089 keeps strict imported limits, protects stale rule dialogs, sanitizes previews',async()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const rect={r1:0,c1:0,r2:0,c2:0},wb=newWorkbook();
  wb.sheets.push(newSheet('Drugi'));
  wb.sheets[0].dv=[{...rect,kind:'decimal',min:1,max:4,minExclusive:true}];
  wb.sheets[0].cf=[{...rect,op:'gt',v1:'1',bg:'red" data-injected="1'}];
  wb.sheets[1].cf=[{...rect,op:'lt',v1:'5',bg:'#def'}];
  localStorage.setItem(key,JSON.stringify({wb}));
  const root=document.body.appendChild(document.createElement('main'));
  const click=(sel:string)=>root.querySelector<HTMLButtonElement>(sel)!.click();
  const submit=()=>root.querySelector('form.modal')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  const read=()=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(key)!).wb;};
  try{
    await mountSheets(root,null);
    click('#dvbtn');
    expect(root.querySelector<HTMLInputElement>('#dv-min-strict')!.checked).toBe(true);
    root.querySelector<HTMLInputElement>('#dv-max')!.value='5';submit();
    expect(read().sheets[0].dv[0]).toMatchObject({kind:'decimal',min:1,max:5,minExclusive:true});
    click('#cfbtn');
    expect(root.querySelector('[data-injected]')).toBeNull();
    click('.tab[data-i="1"]');click('#cf-list [data-del="0"]');
    expect(root.querySelector('#cf-list')).toBeNull();
    expect(read().sheets[0].cf).toHaveLength(1);
    expect(read().sheets[1].cf).toHaveLength(1);
    click('#cfbtn');click('.tab[data-i="0"]');submit();
    expect(root.querySelector('#cf-list')).toBeNull();
    expect(read().sheets[0].cf).toHaveLength(1);
    expect(read().sheets[1].cf).toHaveLength(1);
  }finally{window.dispatchEvent(new Event('paker:leave'));localStorage.removeItem(key);root.remove();vi.unstubAllGlobals();}
});
