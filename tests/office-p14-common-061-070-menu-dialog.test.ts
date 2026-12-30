// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { item, mountMenuBar, mountSaveMenu, sheet } from '../src/menubar';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
function menu(){const root=document.body.appendChild(document.createElement('main')),prior=root.appendChild(document.createElement('button')),before=root.appendChild(document.createElement('div')),run=vi.fn();mountMenuBar(before,[['Plik',[item('Zapisz',run),item('Otwórz',run)]]]);const trigger=root.querySelector<HTMLButtonElement>('[data-m]')!,q=root.querySelector<HTMLInputElement>('.menusearch')!;return {root,prior,trigger,q,run}}
const key=(el:Element,key:string,extras:KeyboardEventInit={})=>{const e=new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true,...extras});el.dispatchEvent(e);return e;};
it('P14-061 menus flip above an anchor with limited lower space and fit narrow viewport',()=>{
 const d=menu();vi.stubGlobal('innerWidth',180);vi.stubGlobal('innerHeight',150);vi.spyOn(HTMLElement.prototype,'scrollHeight','get').mockReturnValue(200);d.trigger.getBoundingClientRect=()=>({top:120,bottom:140,left:10} as DOMRect);d.trigger.click();const pop=document.querySelector<HTMLElement>('.menupop')!;expect(pop.style.top).toBe('auto');expect(pop.style.bottom).toBe('30px');expect(pop.style.maxHeight).toBe('112px');expect(pop.style.minWidth).toBe('172px');expect(pop.style.maxWidth).toBe('172px');
});
it('P14-062 menu scroll inside stays open but a viewport scroll or resize dismisses and restores keyboard focus',()=>{
 const d=menu();d.trigger.focus();key(d.trigger,'ArrowDown');let pop=document.querySelector<HTMLElement>('.menupop')!;pop.dispatchEvent(new Event('scroll'));expect(pop.isConnected).toBe(true);d.root.dispatchEvent(new Event('scroll'));expect(pop.isConnected).toBe(false);expect(document.activeElement).toBe(d.trigger);
 key(d.trigger,'ArrowDown');pop=document.querySelector<HTMLElement>('.menupop')!;window.dispatchEvent(new Event('resize'));expect(pop.isConnected).toBe(false);expect(document.activeElement).toBe(d.trigger);
});
it('P14-063 pointer outside closes menu before a click, while pointer inside preserves it',()=>{
 const d=menu();d.trigger.click();const pop=document.querySelector<HTMLElement>('.menupop')!;pop.dispatchEvent(new Event('pointerdown',{bubbles:true}));expect(pop.isConnected).toBe(true);d.root.dispatchEvent(new Event('pointerdown',{bubbles:true}));expect(pop.isConnected).toBe(false);expect(d.run).not.toHaveBeenCalled();
});
it('P14-064 hidden stale search results cannot intercept arrow navigation',()=>{
 const d=menu();d.q.value='Zapisz';d.q.dispatchEvent(new Event('input'));expect(key(d.q,'ArrowDown').defaultPrevented).toBe(true);d.root.dispatchEvent(new Event('pointerdown',{bubbles:true}));expect(document.querySelector('.menu-hits')).toBeNull();expect(key(d.q,'ArrowUp').defaultPrevented).toBe(false);key(d.q,'Enter');expect(d.run).not.toHaveBeenCalled();
});
it('P14-065 keyboard-focused menu search remembers previous focus on Escape',()=>{const d=menu();d.prior.focus();d.q.focus();expect(document.activeElement).toBe(d.q);key(d.q,'Escape');expect(document.activeElement).toBe(d.prior);});
it('P14-066 menu search has explicit accessible name',()=>{expect(menu().q.getAttribute('aria-label')).toBe('Szukaj w menu');});
it('P14-067 focusout to document input does not pull focus back to save dropdown',()=>{
 document.body.innerHTML='<div><button id="s">Save</button><div id="save-menu"><button>Word</button></div></div><input>';
 const trigger=document.querySelector<HTMLButtonElement>('#s')!,save=document.querySelector<HTMLElement>('#save-menu')!,target=document.querySelector('input')!;mountSaveMenu(trigger,save);trigger.focus();key(trigger,'ArrowDown');expect(document.activeElement).toBe(save.querySelector('button'));target.focus();expect(save.classList.contains('open')).toBe(false);expect(document.activeElement).toBe(target);
});
function modal(){const root=document.body.appendChild(document.createElement('main')),prior=root.appendChild(document.createElement('button')),pick=vi.fn();prior.focus();sheet(root,'Wybierz styl','<button data-v="a">A</button><button data-v="b">B</button>',pick);const wrap=root.querySelector<HTMLElement>('.modal-bg')!,first=wrap.querySelector<HTMLButtonElement>('[data-v=a]')!,last=wrap.querySelector<HTMLButtonElement>('[data-x]')!;return {root,prior,pick,wrap,first,last}}
it('P14-068 shared sheet announces named modal dialog, focuses choice and still executes selection',()=>{const d=modal(),role=d.wrap.querySelector('[role=dialog]')!;expect(role.getAttribute('aria-modal')).toBe('true');expect(role.getAttribute('aria-label')).toBe('Wybierz styl');expect(document.activeElement).toBe(d.first);d.first.click();expect(d.pick).toHaveBeenCalledExactlyOnceWith('a');expect(d.wrap.isConnected).toBe(false);});
it('P14-069 sheet traps Tab at edges and honors composing Escape',()=>{const d=modal();key(d.first,'Tab',{shiftKey:true});expect(document.activeElement).toBe(d.last);key(d.last,'Tab');expect(document.activeElement).toBe(d.first);expect(key(d.first,'Escape',{isComposing:true}).defaultPrevented).toBe(false);expect(d.wrap.isConnected).toBe(true);key(d.first,'Escape');expect(d.wrap.isConnected).toBe(false);expect(d.pick).not.toHaveBeenCalled();});
it('P14-070 sheet cancel restores previous focus; editor teardown removes dialog without re-focusing previous control',()=>{const d=modal();d.last.click();expect(document.activeElement).toBe(d.prior);const next=modal(),focus=vi.spyOn(next.prior,'focus');window.dispatchEvent(new Event('paker:leave'));expect(next.wrap.isConnected).toBe(false);expect(focus).not.toHaveBeenCalled();});
