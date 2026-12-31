import {it,expect,vi} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {importCsv} from '../src/sheets/csv';

it('reads TSV without guessing from commas in a single-column header',()=>{
  const s=importCsv('Miasto, kraj\nŁódź\tPolska','Dane',true);
  expect(s.cells['0,0'].v).toBe('Miasto, kraj');
  expect(s.cells['1,1'].v).toBe('Polska');
});
it('keeps multiline clipboard records, notes and formula semantics',async()=>{
  const root=document.body.appendChild(document.createElement('main'));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const wb=newWorkbook(), sh=wb.sheets[0], k='obp.sheets.draft.v1';
  sh.cells={'0,0':{f:'D1+2',note:'kod',s:{b:true}},'1,0':{v:4,note:'opis'}};
  localStorage.setItem(k,JSON.stringify({wb}));
  try {
    await mountSheets(root,null);
    const grid=root.querySelector<HTMLElement>('#gridwrap')!;
    const press=(key:string)=>grid.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true}));
    const data=new Map<string,string>();
    const fire=(type:string,store=data)=>grid.dispatchEvent(Object.assign(new Event(type,{cancelable:true}),{
      clipboardData:{setData:(k:string,v:string)=>store.set(k,v),getData:(k:string)=>store.get(k)??''}
    }));
    const paste=(text:string)=>fire('paste',new Map([['text/plain',text]]));
    const read=()=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(k)!).wb.sheets[0].cells;};
    fire('copy');press('ArrowRight');fire('paste');
    expect(read()['0,1']).toMatchObject({f:'E1+2',note:'kod'});
    press('ArrowRight');paste(data.get('text/plain')!);
    expect(read()['0,2']).toEqual({v:2});
    press('Home');fire('cut');press('ArrowDown');fire('paste');
    expect(read()['1,0']).toMatchObject({f:'D1+2',note:'kod',s:{b:true}});
    expect(read()['0,0']).toBeUndefined();
    paste('');expect(read()['1,0'].f).toBe('D1+2');
    press('Delete');expect(read()['1,0']).toEqual({note:'kod',s:{b:true}});
    paste('"A\tB\nC ""D"""\t12,34\r\nX\tY\tZ\r\n');
    expect(read()['1,0']).toMatchObject({note:'kod',v:'A\tB\nC "D"'});
    expect(read()['1,1'].v).toBe(12.34);
    expect(read()['2,2'].v).toBe('Z');
    fire('copy');expect(data.get('text/plain')).toContain('"A\tB\nC ""D"""');
    press('Delete');expect(read()['2,2']).toBeUndefined();
    press('Home');paste('2\t3\t4');
    const sum=()=>root.querySelector<HTMLButtonElement>('#sum')!.click();
    press('Home');press('ArrowRight');press('ArrowRight');sum();
    expect(read()['1,2'].v).toBe(4);
    press('ArrowRight');sum();
    expect(read()['1,3'].f).toBe('SUM(A2:C2)');
    press('Home');press('ArrowDown');paste('1\t2\n3\t4\n5\t6');
    sum();expect(read()['5,0'].f).toBe('SUM(A3:A5)');
    expect(read()['5,1'].f).toBe('SUM(B3:B5)');
    press('Home');press('ArrowUp');press('ArrowUp');
    paste('7');press('ArrowDown');press('Delete');sum();
    expect(read()['1,0']).toMatchObject({note:'kod',s:{b:true},f:'SUM(A1:A1)'});
    press('Home');press('ArrowRight');press('ArrowRight');
    paste(Array(16384).fill('X').join('\t'));
    expect(read()['1,2'].v).toBe(4);
    grid.dispatchEvent(new Event('cut',{cancelable:true}));
    expect(read()['1,2'].v).toBe(4);
  } finally {window.dispatchEvent(new Event('paker:leave'));localStorage.removeItem(k);root.remove();vi.unstubAllGlobals();}
});
