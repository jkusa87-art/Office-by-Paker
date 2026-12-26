import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {documentGuard} from '../src/navigation';
import {showCtxMenu,closeCtxMenu} from '../src/ctxpopup';

it('044 replacing identical text preserves mixed marks and counts only changed occurrences',()=>{
  const editor=new Editor({extensions:createExtensions(),content:'<p><b>ko</b>t KOT</p>'});
  try {
    const ad=writerFindAdapter(editor);
    const original=editor.state.doc;
    ad.search('kot',{matchCase:false,whole:false});
    ad.replaceCurrent('kot');
    expect(editor.state.doc.eq(original)).toBe(true);
    ad.search('kot',{matchCase:false,whole:false});
    expect(ad.replaceAll('kot')).toBe(1);
    expect(editor.getText()).toBe('kot kot');
    expect(editor.state.doc.firstChild?.firstChild?.marks.some(m=>m.type.name==='bold')).toBe(true);
    expect(ad.replaceAll('kot')).toBe(0);
  } finally {editor.destroy();}
});
it('045 an obsolete leave dialog cancels without writing or discarding a later document',async()=>{
  const root=document.body.appendChild(document.createElement('main'));
  const saveDraft=vi.fn(),discard=vi.fn();
  const leave=documentGuard(root,{dirty:()=>true,saveDraft,discard});
  const result=leave(), second=leave();
  const button=root.querySelector<HTMLButtonElement>('[data-action=save]')!;
  window.dispatchEvent(new Event('paker:leave'));
  expect(await Promise.all([result,second])).toEqual([false,false]);
  button.click();
  expect(saveDraft).not.toHaveBeenCalled();expect(discard).not.toHaveBeenCalled();
  expect(root.querySelector('.leave-dialog')).toBeNull();
  expect(await leave()).toBe(false);
  root.remove();
});
it('046 context menu supports keyboard selection and restores editor focus on dismissal',()=>{
  const editor=document.body.appendChild(document.createElement('button'));
  editor.focus();const one=vi.fn(),two=vi.fn();
  const key=(key:string)=>document.activeElement!.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true}));
  try {
    showCtxMenu(10,10,[['One',one],'-',['Two',two]]);
    const menu=document.querySelector('[role=menu].ctxmenu')!;
    expect(menu).toBeTruthy();
    key('ArrowDown');expect(document.activeElement?.textContent).toContain('One');
    key('End');expect(document.activeElement?.textContent).toContain('Two');
    key('Enter');expect(two).toHaveBeenCalledOnce();expect(one).not.toHaveBeenCalled();
    expect(document.activeElement).toBe(editor);
    showCtxMenu(10,10,[['One',one]]);
    key('ArrowDown');key('Escape');
    expect(document.activeElement).toBe(editor);expect(document.querySelector('.ctxmenu')).toBeNull();
  } finally {closeCtxMenu();editor.remove();}
});
