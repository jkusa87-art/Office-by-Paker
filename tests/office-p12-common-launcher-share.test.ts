// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { mountLauncher } from '../src/launcher';
import { mountShare } from '../src/share';
vi.mock('../src/recent',()=>({getRecent:vi.fn(),listRecent:vi.fn().mockResolvedValue([]),removeRecent:vi.fn()}));
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
const root=()=>document.body.appendChild(document.createElement('main'));
function drop(el:HTMLElement,file:File){const e=new Event('drop',{bubbles:true,cancelable:true});Object.defineProperty(e,'dataTransfer',{value:{files:[file]}});el.dispatchEvent(e);}
function shareRoot(enabled=true){const el=root();el.innerHTML='<div><button id="save"></button><div id="savemenu"><button data-fmt="docx" '+(enabled?'':'disabled')+'>Word</button></div></div>';const prepare=vi.fn<Parameters<typeof mountShare>[2]>(async(_,deliver)=>{await deliver('a.docx','abc','text/plain');});mountShare(el,()=>{throw Error('unexpected PDF');},prepare);el.querySelector<HTMLButtonElement>('#share')!.click();return {el,prepare,bg:document.querySelector<HTMLElement>('.sharedlg')!,send:document.querySelector<HTMLButtonElement>('[data-t=gmail]')!,close:document.querySelector<HTMLButtonElement>('[data-t=close]')!,sel:document.querySelector<HTMLSelectElement>('.sharedlg select')!};}
it('P12-001 resolves mislabeled zipped office files in launcher with known suffix; retains original plain files',async()=>{
 const el=root(),open=vi.fn(); mountLauncher(el,open);
 const zip=new JSZip();zip.file('word/document.xml','<document/>');const buf=await zip.generateAsync({type:'arraybuffer'});
 drop(el,new File([buf],'wrong.xlsx'));await vi.waitFor(()=>expect(open).toHaveBeenCalledOnce());
 expect(open.mock.calls[0][0].name).toBe('wrong.docx');expect(open.mock.calls[0][1]).toBe('dokumenty');
 const plain=new File(['a,b'],'plain.csv');drop(el,plain);await vi.waitFor(()=>expect(open).toHaveBeenLastCalledWith(plain,'tabele'));
});
it('P12-002 preserves share modal during IME Escape and Tab, ordinary Escape closes',()=>{
 const d=shareRoot(); const e=new KeyboardEvent('keydown',{key:'Escape',isComposing:true,bubbles:true,cancelable:true});d.sel.dispatchEvent(e);expect(d.bg.isConnected).toBe(true);expect(e.defaultPrevented).toBe(false);
 const tab=new KeyboardEvent('keydown',{key:'Tab',isComposing:true,bubbles:true,cancelable:true});d.sel.dispatchEvent(tab);expect(tab.defaultPrevented).toBe(false);
 d.sel.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));expect(d.bg.isConnected).toBe(false);
});
it('P12-003 disables unavailable share actions and focuses close if there is no export format',()=>{
 const d=shareRoot(false);expect(d.sel.disabled).toBe(true);expect(d.send.disabled).toBe(true);expect(document.activeElement).toBe(d.close);d.send.click();expect(d.prepare).not.toHaveBeenCalled();
});
it('P12-004 downloads instead of failing if the browser reports canShare but lacks share or throws during capability check',async()=>{
 for(const nav of [{canShare:()=>true},{canShare:()=>{throw Error('unsupported');},share:vi.fn()}]){
  vi.stubGlobal('navigator',nav);
  const a=vi.spyOn(HTMLAnchorElement.prototype,'click').mockImplementation(()=>{});const w=vi.spyOn(window,'open').mockImplementation(()=>null);
  vi.stubGlobal('URL',{createObjectURL:()=> 'blob:p12',revokeObjectURL:()=>{}});
  const d=shareRoot();d.send.click();await vi.waitFor(()=>expect(w).toHaveBeenCalledOnce());expect(a).toHaveBeenCalledOnce();expect(d.prepare).toHaveBeenCalledOnce();
  window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();
 }
});
