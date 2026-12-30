// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { printJob } from '../src/printing';
import { item, mountMenuBar } from '../src/menubar';
import { dialog } from '../src/ui';

const job = {name:'Report',paper:{width:210,height:297},landscape:false,html:'paper'};
const bridge = () => {
 const p={printers:vi.fn().mockResolvedValue({list:[{name:'A'}],def:'A',props:false}),pdf:vi.fn().mockRejectedValue(Error('preview unavailable')),print:vi.fn().mockResolvedValue({ok:true}),savePdf:vi.fn(),printerProps:vi.fn()};
 vi.stubGlobal('paker',p);return p;
};
const key=(el:Element,k:string,opts:KeyboardEventInit={})=>el.dispatchEvent(new KeyboardEvent('keydown',{key:k,bubbles:true,cancelable:true,...opts}));
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.unstubAllGlobals();localStorage.clear();});
it('print dialog exposes its role, wraps focus, excludes hidden range, restores focus on Escape',async()=>{
 bridge();const previous=document.body.appendChild(document.createElement('button'));previous.focus();await printJob(job);
 const form=document.querySelector<HTMLFormElement>('.printdlg form')!;
 expect(form.getAttribute('role')).toBe('dialog');expect(form.getAttribute('aria-modal')).toBe('true');expect(form.getAttribute('aria-label')).toBe('Drukuj');
 const first=form.querySelector<HTMLSelectElement>('[name=device]')!,last=form.querySelector<HTMLButtonElement>('[data-x=print]')!;
 expect(document.activeElement).toBe(first);key(first,'Tab',{shiftKey:true});expect(document.activeElement).toBe(last);
 key(last,'Tab');expect(document.activeElement).toBe(first);
 key(first,'Escape');expect(form.isConnected).toBe(false);expect(document.activeElement).toBe(previous);
});
it('waits for pending preview capture before submitting the native print job',async()=>{
 const p=bridge();let reject!: (e:Error)=>void;p.pdf.mockReturnValueOnce(new Promise((_,r)=>reject=r));
 const pending=printJob(job);await vi.waitFor(()=>expect(p.pdf).toHaveBeenCalledOnce());
 document.querySelector<HTMLButtonElement>('[data-x=print]')!.click();
 await Promise.resolve();await Promise.resolve();expect(p.print).not.toHaveBeenCalled();
 reject(Error('preview canceled'));await pending;await vi.waitFor(()=>expect(p.print).toHaveBeenCalledOnce());expect(document.querySelector('.printdlg')).toBeNull();
});
function menu(){const root=document.body.appendChild(document.createElement('main')),toolbar=root.appendChild(document.createElement('div')),run=vi.fn();mountMenuBar(toolbar,[['Plik',[item('Zapisz',run)]]]);return {root,run};}
it('restores keyboard focus to the menu trigger when a command does not move focus',()=>{
 const {root,run}=menu();const trigger=root.querySelector<HTMLButtonElement>('[data-m]')!;trigger.focus();key(trigger,'ArrowDown');
 const command=document.querySelector<HTMLButtonElement>('.menupop button')!;expect(document.activeElement).toBe(command);
 command.click();expect(run).toHaveBeenCalledOnce();expect(document.activeElement).toBe(trigger);
});
it('dismisses search results on Tab without suppressing normal focus navigation',()=>{
 const {root,run}=menu(),q=root.querySelector<HTMLInputElement>('.menusearch')!;q.focus();q.value='Zapisz';q.dispatchEvent(new Event('input',{bubbles:true}));
 expect(document.querySelector('.menu-hits')).not.toBeNull();expect(key(q,'Tab')).toBe(true);
 expect(document.querySelector('.menu-hits')).toBeNull();key(q,'Enter');expect(run).not.toHaveBeenCalled();
});
it('does not cancel a text dialog when Escape is used by an active IME',async()=>{
 const root=document.body.appendChild(document.createElement('main'));const pending=dialog(root,'Nazwa',[{label:'Nazwa',value:'A'}]);
 const input=root.querySelector<HTMLInputElement>('input')!;key(input,'Escape',{isComposing:true});expect(input.isConnected).toBe(true);
 key(input,'Escape');expect(await pending).toBeNull();expect(input.isConnected).toBe(false);
});
