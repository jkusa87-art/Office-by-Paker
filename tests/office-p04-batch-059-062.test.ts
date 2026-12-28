import {afterEach,it,expect,vi} from 'vitest';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {listBookmarks} from '../src/writer/fields';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
for (const proto of [Text.prototype,Range.prototype] as any[]) {
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
}
async function setup(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
  const root=document.body.appendChild(document.createElement('main'));await mountWriter(root,null);
  const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
  const click=(q:string)=>root.querySelector<HTMLButtonElement>(q)!.click();
  const submit=async(...values:string[])=>{
    const f=root.querySelector<HTMLFormElement>('form.modal')!;
    values.forEach((v,i)=>{(f.elements.namedItem('f'+i) as HTMLInputElement).value=v;});
    f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    await Promise.resolve();
  };
  return {root,ed,click,submit};
}
it('P04-059 stale reference picker does not insert a bookmark or reference into changed content',async()=>{
  const {root,ed,click}=await setup();
  ed.commands.setContent('<h1>Stary tytuł</h1><p>Treść</p>');ed.commands.setTextSelection(15);
  click('#xref');expect(root.querySelector('.modal [data-v="0"]')).toBeTruthy();
  ed.commands.setContent('<p>Nowa treść</p>');
  click('.modal [data-v="0"]');
  expect(ed.getText()).toBe('Nowa treść');expect(listBookmarks(ed.state.doc)).toHaveLength(0);
});
it('P04-060 hyperlink dialog does not alter a newer selection or document',async()=>{
  const {ed,click,submit}=await setup();
  ed.commands.setContent('<p>pierwszy drugi</p>');ed.commands.setTextSelection({from:1,to:9});
  click('#link');ed.commands.setTextSelection({from:10,to:15});
  await submit('https://example.com');
  expect(ed.getHTML()).not.toContain('<a ');
  click('#link');await submit('https://example.com');
  expect(ed.getHTML()).toContain('href="https://example.com"');
});
it('P04-061 writer table creation refuses invalid sizes and stale selection while valid dimensions still work',async()=>{
  const {ed,click,submit}=await setup();
  ed.commands.setContent('<p>Treść</p>');ed.commands.setTextSelection(2);
  click('#table');await submit('2.5','3');expect(ed.getHTML()).not.toContain('<table');
  click('#table');await submit('51','3');expect(ed.getHTML()).not.toContain('<table');
  click('#table');ed.commands.setTextSelection(3);await submit('2','3');expect(ed.getHTML()).not.toContain('<table');
  click('#table');await submit('2','3');
  expect(ed.state.doc.firstChild?.type.name==='table'||ed.getHTML().includes('<table')).toBe(true);
  expect(ed.view.dom.querySelectorAll('td,th')).toHaveLength(6);
});
it('P04-062 deleting a displayed custom style preserves concurrently added and changed styles',async()=>{
  const key='obp-my-styles',a={name:'A',attrs:{}},b={name:'B',attrs:{spaceBefore:3}},c={name:'C',attrs:{}};
  localStorage.setItem(key,JSON.stringify([a,b]));
  const {root,submit}=await setup();
  const open=()=>{
    const s=root.querySelector<HTMLInputElement>('.menusearch')!;
    s.value='Usuń własny styl';s.dispatchEvent(new Event('input'));
    s.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter'}));
  };
  open();expect(root.querySelector('form.modal')).toBeTruthy();
  localStorage.setItem(key,JSON.stringify([a,b,c]));
  await submit('A');expect(JSON.parse(localStorage.getItem(key)!)).toEqual([b,c]);
  open();const changed={...b,attrs:{spaceBefore:7}};
  localStorage.setItem(key,JSON.stringify([changed,c]));
  await submit('B');expect(JSON.parse(localStorage.getItem(key)!)).toEqual([changed,c]);
});
