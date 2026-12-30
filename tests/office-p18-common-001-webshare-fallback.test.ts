// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { mountShare } from '../src/share';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
function setup(share:()=>Promise<void>){
  vi.stubGlobal('navigator',{canShare:()=>true,share});
  const download=vi.spyOn(HTMLAnchorElement.prototype,'click').mockImplementation(()=>{});
  const opened=vi.spyOn(window,'open').mockImplementation(()=>null);
  vi.stubGlobal('URL',{createObjectURL:()=> 'blob:p18-share',revokeObjectURL:()=>{}});
  const root=document.body.appendChild(document.createElement('main'));
  root.innerHTML='<div><button id="save"></button><div id="savemenu"><button data-fmt="docx">Word</button></div></div>';
  const prepare=vi.fn<Parameters<typeof mountShare>[2]>(async(_,deliver)=>{await deliver('a.docx','abc','text/plain')});
  mountShare(root,()=>{throw Error('unexpected PDF');},prepare);
  root.querySelector<HTMLButtonElement>('#share')!.click();
  const dialog=document.querySelector<HTMLElement>('.sharedlg')!;
  return {dialog,download,opened,prepare,send:dialog.querySelector<HTMLButtonElement>('[data-t=gmail]')!,close:dialog.querySelector<HTMLButtonElement>('[data-t=close]')!,note:dialog.querySelector<HTMLElement>('.share-note')!};
}
it.each(['NotAllowedError','NotSupportedError'])('falls back to download and explicit attachment after %s without exporting twice',async name=>{
  const share=vi.fn().mockRejectedValue(new DOMException('unavailable',name));
  const d=setup(share);d.send.click();
  await vi.waitFor(()=>expect(d.note.textContent).toContain('Pobrałem'));
  expect(share).toHaveBeenCalledOnce();
  expect(d.download).toHaveBeenCalledOnce();
  expect(d.prepare).toHaveBeenCalledOnce();
  expect(d.note.querySelector('a')?.href).toContain('mail.google.com');
});
it('does not silently download or open a service after cancellation or an ambiguous share failure',async()=>{
  for(const name of ['AbortError','DataError']){
    const d=setup(vi.fn().mockRejectedValue(new DOMException('failed',name)));d.send.click();
    await vi.waitFor(()=>expect(d.send.disabled).toBe(false));
    expect(d.download).not.toHaveBeenCalled();expect(d.opened).not.toHaveBeenCalled();
    d.close.click();vi.restoreAllMocks();vi.unstubAllGlobals();
  }
});
it('does not download after a pending system share rejects after the dialog closed',async()=>{
  let reject!:(e:unknown)=>void;
  const share=vi.fn(()=>new Promise<void>((_,r)=>reject=r));
  const d=setup(share);d.send.click();await vi.waitFor(()=>expect(share).toHaveBeenCalledOnce());
  d.close.click();reject(new DOMException('unavailable','NotAllowedError'));
  await new Promise(resolve=>setTimeout(resolve,0));
  expect(d.download).not.toHaveBeenCalled();expect(d.opened).not.toHaveBeenCalled();
});
