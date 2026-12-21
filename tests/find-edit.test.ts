import {it,expect,vi} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {mountSheets} from '../src/sheets/sheetapp';
import {mountFindBar,makeRegex} from '../src/findbar';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';

it('matches only complete words with combining marks',()=>{
  expect('a\u0301 a'.match(makeRegex('a',{whole:true,matchCase:false})!)).toEqual(['a']);
});
it('search bar respects composition, keyboard control and focus',()=>{
  const root=document.body.appendChild(document.createElement('main'));
  const prev=root.appendChild(document.createElement('button'));
  prev.focus();
  const step=vi.fn(()=>({index:1,total:2})), replaceCurrent=vi.fn(()=>({index:1,total:2}));
  const bar=mountFindBar(root,{search:()=>2,step,replaceCurrent,replaceAll:()=>0,clear(){},seed:()=>'abc'});
  bar.open();
  const q=root.querySelector<HTMLInputElement>('.fb-q')!;
  const r=root.querySelector<HTMLInputElement>('.fb-r')!;
  const press=(el:Element,key:string,extra:KeyboardEventInit={})=>el.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,...extra}));
  q.value='def';bar.open(true);expect(q.value).toBe('def');
  press(r,'Enter',{isComposing:true});expect(replaceCurrent).not.toHaveBeenCalled();
  press(r,'f',{ctrlKey:true});expect(document.activeElement).toBe(q);
  press(q,'h',{ctrlKey:true});expect(document.activeElement).toBe(r);
  press(r,'F3',{shiftKey:true});expect(step).toHaveBeenLastCalledWith(-1);
  press(r,'g',{ctrlKey:true});expect(step).toHaveBeenLastCalledWith(1);
  root.querySelector<HTMLButtonElement>('[data-a=regex]')!.click();
  q.value='(';q.dispatchEvent(new Event('input'));
  const next=root.querySelector<HTMLButtonElement>('[data-a=next]')!;
  next.click();expect(root.querySelector('.fb-count')?.textContent).toBe('Błędny wzorzec');
  press(next,'Escape');expect(document.activeElement).toBe(prev);
  root.remove();
});
it('progresses beyond newly inserted matches and wraps after last match',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p>kot i kot</p>'});
  const ad=writerFindAdapter(ed);
  ad.search('kot',{matchCase:false,whole:false});
  expect(ad.replaceCurrent('kot kot').index).toBe(3);
  expect(ad.replaceCurrent('pies').index).toBe(1);
  expect(ed.getText()).toBe('kot kot i pies');
  ed.destroy();
});
it.each([false,true])('sheet replacement preserves text, notes and protection=%s',async protect=>{
  const root=document.body.appendChild(document.createElement('main'));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const wb=newWorkbook(), sh=wb.sheets[0], k='obp.sheets.draft.v1';
  sh.protect=protect; sh.cells={'0,0':{v:'0012',note:'kod'},'1,0':{v:'0012'}};
  localStorage.setItem(k,JSON.stringify({wb}));
  try {
    await mountSheets(root,null);
    window.dispatchEvent(new KeyboardEvent('keydown',{ctrlKey:true,key:'h'}));
    const r=root.querySelector<HTMLInputElement>('.fb-r')!;
    const press=(a:string)=>root.querySelector<HTMLButtonElement>('[data-a='+a+']')!.click();
    r.value='00123';press('rep');
    if(!protect) expect(root.querySelector('.fb-count')?.textContent).toBe('2/2');
    window.dispatchEvent(new Event('pagehide'));
    const read=()=>JSON.parse(localStorage.getItem(k)!).wb.sheets[0].cells;
    expect(read()['0,0']).toMatchObject({v:protect?'0012':'00123',note:'kod'});
    r.value='=2+2';press('repall');window.dispatchEvent(new Event('pagehide'));
    expect(read()['1,0'].v).toBe(protect?'0012':'=2+2');
    if(protect) expect(root.querySelector('.fb-count')?.textContent).not.toContain('zamieniono');
  } finally {window.dispatchEvent(new Event('paker:leave'));localStorage.removeItem(k);root.remove();vi.unstubAllGlobals();}
});
