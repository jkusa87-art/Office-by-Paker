// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { sniffExt } from '../src/native';
import { mountShare } from '../src/share';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
function shareRoot(prepare:Parameters<typeof mountShare>[2]){
 const root=document.body.appendChild(document.createElement('main'));root.innerHTML='<div><button id="save"></button><div id="savemenu"><button data-fmt="docx">Word</button></div></div>';
 mountShare(root,()=>{throw Error('unexpected PDF');},prepare);root.querySelector<HTMLButtonElement>('#share')!.click();
 const bg=document.querySelector<HTMLElement>('.sharedlg')!,send=bg.querySelector<HTMLButtonElement>('[data-t=gmail]')!,close=bg.querySelector<HTMLButtonElement>('[data-t=close]')!,note=bg.querySelector<HTMLElement>('.share-note')!;
 return {bg,send,close,note};
}
function web(){vi.stubGlobal('navigator',{});vi.spyOn(HTMLAnchorElement.prototype,'click').mockImplementation(()=>{});vi.stubGlobal('URL',{createObjectURL:()=> 'blob:p13',revokeObjectURL:()=>{}});return vi.spyOn(window,'open').mockImplementation(()=>null);}
it('P13-057 bounded ODF MIME sniff resolves normal tokens and rejects oversized compressed metadata',async()=>{
 const good=new JSZip();good.file('mimetype','application/vnd.oasis.opendocument.text');
 expect(await sniffExt(await good.generateAsync({type:'arraybuffer',compression:'DEFLATE'}))).toBe('odt');
 const bad=new JSZip();bad.file('mimetype','application/vnd.oasis.opendocument.text'+' '.repeat(2*1024*1024));
 expect(await sniffExt(await bad.generateAsync({type:'arraybuffer',compression:'DEFLATE'}))).toBeNull();
});
it('P13-058 share errors are exposed in a polite atomic status region',async()=>{
 const d=shareRoot(async()=>{throw Error('test failure');});expect(d.note.getAttribute('role')).toBe('status');expect(d.note.getAttribute('aria-live')).toBe('polite');expect(d.note.getAttribute('aria-atomic')).toBe('true');d.send.click();await vi.waitFor(()=>expect(d.note.textContent).toContain('test failure'));
});
it('P13-059 send actions are disabled while exporting, Close stays focusable, and controls recover after error',async()=>{
 let reject!:(e:Error)=>void;
 const d=shareRoot(()=>new Promise((_,r)=>reject=r));d.send.focus();d.send.click();
 expect(Array.from(d.bg.querySelectorAll<HTMLButtonElement>('.share-to button')).every(b=>b.disabled)).toBe(true);
 expect(d.close.disabled).toBe(false);expect(document.activeElement).toBe(d.close);
 reject(Error('test failure'));await vi.waitFor(()=>expect(d.send.disabled).toBe(false));
 expect(document.activeElement).toBe(d.send);expect(d.bg.isConnected).toBe(true);
});
it('P13-060 downloaded files offer an actionable service link even if auto opening returns null',async()=>{
 const opened=web(),d=shareRoot(async(_,deliver)=>{await deliver('a.docx','abc','text/plain')});
 d.send.click();await vi.waitFor(()=>expect(d.note.querySelector('a')).not.toBeNull());
 const a=d.note.querySelector('a')!;expect(a.href).toBe('https://mail.google.com/mail/?view=cm&fs=1');expect(a.rel).toBe('noopener noreferrer');expect(a.target).toBe('_blank');expect(opened).toHaveBeenCalledOnce();expect(d.note.textContent).toContain('Pobrałem');
});
