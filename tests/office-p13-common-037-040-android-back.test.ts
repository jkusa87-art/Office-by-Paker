// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { closeEditorPopup } from '../src/navigation';
import { showCtxMenu, closeCtxMenu } from '../src/ctxpopup';
import { mountMenuBar, mountSaveMenu, item } from '../src/menubar';
import { mountFindBar } from '../src/findbar';
afterEach(()=>{closeCtxMenu();window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();});
it('P13-037 system Back dismisses a context menu independently of document navigation',()=>{
 const trigger=document.body.appendChild(document.createElement('button'));trigger.focus();
 const run=vi.fn();showCtxMenu(20,30,[['Command',run]]);
 document.querySelector<HTMLElement>('.ctxmenu button')!.focus();
 expect(closeEditorPopup(document)).toBe(true);expect(document.querySelector('.ctxmenu')).toBeNull();expect(document.activeElement).toBe(trigger);expect(run).not.toHaveBeenCalled();expect(closeEditorPopup(document)).toBe(false);
});
it('P13-038 system Back dismisses both normal command menus and search results without executing commands',()=>{
 const root=document.body.appendChild(document.createElement('main')),before=root.appendChild(document.createElement('div')),run=vi.fn();mountMenuBar(before,[['Edit',[item('Command',run)]]]);
 const trigger=root.querySelector<HTMLButtonElement>('[data-m]')!;trigger.click();
 expect(document.querySelector('.menupop')).not.toBeNull();expect(closeEditorPopup(document)).toBe(true);expect(trigger.getAttribute('aria-expanded')).toBe('false');
 const search=root.querySelector<HTMLInputElement>('.menusearch')!;search.value='Command';search.dispatchEvent(new Event('input'));
 expect(document.querySelector('.menu-hits')).not.toBeNull();expect(closeEditorPopup(document)).toBe(true);expect(document.querySelector('.menu-hits')).toBeNull();expect(search.value).toBe('');expect(run).not.toHaveBeenCalled();
});
it('P13-039 system Back dismisses the save dropdown even if focus is outside it',()=>{
 const root=document.body.appendChild(document.createElement('main'));root.innerHTML='<div><button id="save">Save</button><div id="savemenu"><button>Word</button></div></div>';
 const trigger=root.querySelector<HTMLButtonElement>('#save')!,menu=root.querySelector<HTMLElement>('#savemenu')!;mountSaveMenu(trigger,menu);trigger.click();expect(menu.classList.contains('open')).toBe(true);
 expect(closeEditorPopup(document)).toBe(true);expect(menu.classList.contains('open')).toBe(false);expect(trigger.getAttribute('aria-expanded')).toBe('false');expect(document.activeElement).toBe(trigger);
});
it('P13-040 system Back closes Find and Replace and returns focus to the prior editor',()=>{
 const root=document.body.appendChild(document.createElement('main')),editor=root.appendChild(document.createElement('textarea'));editor.focus();
 const clear=vi.fn(),bar=mountFindBar(root,{search:()=>0,step:()=>({index:0,total:0}),replaceCurrent:()=>({index:0,total:0}),replaceAll:()=>0,clear});
 bar.open(true);expect(root.querySelector<HTMLElement>('.findbar')!.hidden).toBe(false);expect(closeEditorPopup(document)).toBe(true);
 expect(root.querySelector<HTMLElement>('.findbar')!.hidden).toBe(true);expect(clear).toHaveBeenCalledOnce();expect(document.activeElement).toBe(editor);expect(closeEditorPopup(document)).toBe(false);
});
