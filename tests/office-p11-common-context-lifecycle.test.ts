import {afterEach,expect,it,vi} from 'vitest';
import {showCtxMenu,closeCtxMenu} from '../src/ctxpopup';
afterEach(()=>{closeCtxMenu();document.body.replaceChildren();});
const opener=()=>{const el=document.createElement('button');document.body.appendChild(el);el.focus();return el;};
it('lets IME consume Escape and Tab before dismissing a keyboard context menu',()=>{
 const origin=opener(),action=vi.fn();showCtxMenu(5,5,[['Zmień nazwę',action]]);
 const item=document.querySelector<HTMLButtonElement>('.ctxmenu button')!;item.focus();
 for(const key of ['Escape','Tab','Enter']){
  const event=new KeyboardEvent('keydown',{key,isComposing:true,bubbles:true,cancelable:true});
  item.dispatchEvent(event);expect(event.defaultPrevented).toBe(false);expect(document.querySelector('.ctxmenu')).not.toBeNull();
 }
 expect(action).not.toHaveBeenCalled();item.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));expect(document.querySelector('.ctxmenu')).toBeNull();expect(document.activeElement).toBe(origin);
});
it('dismisses stale context menus on viewport changes or window blur and restores keyboard focus on resize',()=>{
 const origin=opener(),action=vi.fn();showCtxMenu(5,5,[['Zmień nazwę',action]]);
 const item=document.querySelector<HTMLButtonElement>('.ctxmenu button')!;item.focus();
 window.dispatchEvent(new Event('resize'));expect(document.querySelector('.ctxmenu')).toBeNull();expect(document.activeElement).toBe(origin);
 showCtxMenu(3,3,[['Zmień nazwę',action]]);
 window.dispatchEvent(new Event('blur'));expect(document.querySelector('.ctxmenu')).toBeNull();expect(action).not.toHaveBeenCalled();
 // A subsequent menu can be opened and invoked normally.
 showCtxMenu(2,2,[['Zmień nazwę',action]]);
 document.querySelector<HTMLButtonElement>('.ctxmenu button')!.click();expect(action).toHaveBeenCalledTimes(1);
});
