// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { mountMobile, saveActions } from '../src/mobile';
import { documentGuard } from '../src/navigation';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
const tick=()=>new Promise<void>(resolve=>queueMicrotask(resolve));
function mobile(){const root=document.body.appendChild(document.createElement('main'));root.innerHTML='<div class="writer"><div class="topbar"><button id="undo">Undo</button><button id="redo">Redo</button></div><div class="toolbar"><select id="font"><option value="A">A</option></select></div></div>';mountMobile(root,{bar:[{select:'font',title:'Czcionka'}],insert:[],more:[],save:()=>{}});return root;}
it('P12-057 mobile select follows a replaced desktop control and refuses missing source',async()=>{
 const root=mobile(),original=root.querySelector<HTMLSelectElement>('#font')!,clone=root.querySelector<HTMLSelectElement>('.m-select')!;
 const replacement=document.createElement('select');replacement.id='font';replacement.innerHTML='<option value="B">B</option><option value="C">C</option>';original.replaceWith(replacement);await tick();
 expect(Array.from(clone.options).map(x=>x.value)).toEqual(['B','C']);const listener=vi.fn();replacement.addEventListener('change',listener);clone.value='C';clone.dispatchEvent(new Event('change'));expect(replacement.value).toBe('C');expect(listener).toHaveBeenCalledOnce();
 replacement.remove();await tick();expect(clone.disabled).toBe(true);
});
it('P12-058 mobile save list omits blocked actions and rejects detached or newly disabled sources',()=>{
 const root=document.body.appendChild(document.createElement('main'));root.innerHTML='<div id="savemenu"><button data-fmt="docx">Word</button><button data-fmt="odt" disabled>ODT</button><button data-fmt="pdf" hidden>PDF</button></div>';
 const [word]=saveActions(root);expect(saveActions(root)).toHaveLength(1);
 const src=root.querySelector<HTMLButtonElement>('[data-fmt=docx]')!,listener=vi.fn();src.addEventListener('click',listener);word[1]?.();expect(listener).toHaveBeenCalledOnce();src.disabled=true;word[1]?.();src.disabled=false;src.remove();word[1]?.();expect(listener).toHaveBeenCalledOnce();
});
it('P12-059 unsaved-document guard preserves composition and chooses edge correctly when tab focus escaped',async()=>{
 const root=document.body.appendChild(document.createElement('main')),guard=documentGuard(root,{dirty:()=>true,saveDraft:vi.fn(),discard:vi.fn()});const pending=guard();
 const bg=root.querySelector<HTMLElement>('.leave-dialog')!,cancel=bg.querySelector<HTMLButtonElement>('[data-action=cancel]')!,save=bg.querySelector<HTMLButtonElement>('[data-action=save]')!;
 const ime=new KeyboardEvent('keydown',{key:'Escape',isComposing:true,bubbles:true,cancelable:true});cancel.dispatchEvent(ime);expect(ime.defaultPrevented).toBe(false);expect(bg.isConnected).toBe(true);
 cancel.blur();bg.dispatchEvent(new KeyboardEvent('keydown',{key:'Tab',shiftKey:true,bubbles:true,cancelable:true}));expect(document.activeElement).toBe(save);
 save.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));await expect(pending).resolves.toBe(false);expect(bg.isConnected).toBe(false);
});
