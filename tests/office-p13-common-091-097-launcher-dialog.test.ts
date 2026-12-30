// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { mountLauncher } from '../src/launcher';
import { listRecent,removeRecent } from '../src/recent';
import { dialog,toast } from '../src/ui';
vi.mock('../src/recent',()=>({getRecent:vi.fn(),listRecent:vi.fn().mockResolvedValue([]),removeRecent:vi.fn().mockResolvedValue(true)}));
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.clearAllMocks();});
const root=()=>document.body.appendChild(document.createElement('main'));
function drop(el:HTMLElement,files:File[]){const e=new Event('drop',{bubbles:true,cancelable:true});Object.defineProperty(e,'dataTransfer',{value:{files}});el.dispatchEvent(e);}
it('P13-091 unsupported non-ZIP file reads only the prefix, not its complete contents',async()=>{
 const el=root(),open=vi.fn(),file=new File(['not a ZIP'],'large.bin'),read=vi.fn().mockRejectedValue(Error('must not read full file'));
 Object.defineProperty(file,'arrayBuffer',{value:read});mountLauncher(el,open);drop(el,[file]);
 await vi.waitFor(()=>expect(el.querySelector('#msg')?.textContent).toContain('.bin'));expect(read).not.toHaveBeenCalled();expect(open).not.toHaveBeenCalled();
});
it('P13-092 warns about multi-file drop rather than opening just the first file',()=>{
 const el=root(),open=vi.fn();mountLauncher(el,open);drop(el,[new File(['a'],'a.txt'),new File(['b'],'b.txt')]);
 expect(el.querySelector('#msg')?.textContent).toContain('jeden plik');expect(open).not.toHaveBeenCalled();
});
it('P13-093 announces the active read and clears the previous message when a new file opens',async()=>{
 const el=root(),open=vi.fn();mountLauncher(el,open);
 const msg=el.querySelector<HTMLElement>('#msg')!;expect(msg.getAttribute('role')).toBe('status');expect(msg.getAttribute('aria-live')).toBe('polite');
 msg.textContent='old error';let complete!:(b:ArrayBuffer)=>void;const file=new File(['test'],'a.txt');
 Object.defineProperty(file,'slice',{value:()=>({arrayBuffer:()=>new Promise<ArrayBuffer>(r=>complete=r)})});drop(el,[file]);
 expect(msg.textContent).toBe('Odczytuję plik…');complete(new Uint8Array([0,1,2,3]).buffer);
 await vi.waitFor(()=>expect(open).toHaveBeenCalledWith(file,'dokumenty'));expect(msg.textContent).toBe('');
});
it('P13-094 removes only one recent item, warns on failed removal, and keeps other recent items',async()=>{
 vi.mocked(listRecent).mockResolvedValueOnce([{id:'doc:a',name:'a.docx',target:'dokumenty',size:1,ts:0},{id:'doc:b',name:'b.docx',target:'dokumenty',size:1,ts:0}]);
 vi.mocked(removeRecent).mockResolvedValueOnce(false).mockResolvedValueOnce(true);
 const el=root(),open=vi.fn();mountLauncher(el,open);await Promise.resolve();
 const remove=el.querySelector<HTMLButtonElement>('.rremove')!;remove.click();
 await vi.waitFor(()=>expect(el.querySelector('#msg')?.textContent).toContain('Nie udało się usunąć'));
 expect(el.querySelectorAll('.ritem')).toHaveLength(2);remove.click();
 await vi.waitFor(()=>expect(el.querySelectorAll('.ritem')).toHaveLength(1));expect(el.querySelector('.ritem')?.textContent).toContain('b.docx');
 expect(removeRecent).toHaveBeenCalledWith('doc:a');expect(open).not.toHaveBeenCalled();
});
it('P13-095 toast is a polite accessible status',()=>{
 const el=root();toast(el,'Zapisano plik');const t=el.querySelector('.toast')!;
 expect(t.getAttribute('role')).toBe('status');expect(t.getAttribute('aria-live')).toBe('polite');expect(t.textContent).toBe('Zapisano plik');
});
it('P13-096 unknown current selection is preserved and can be submitted without changing it',async()=>{
 const el=root(),p=dialog(el,'Format',[{label:'Style',value:'Imported style',options:['Standard','Compact']}]);
 const sel=el.querySelector('select')!;expect(sel.value).toBe('Imported style');expect([...sel.options].map(o=>o.value)).toEqual(['Imported style','Standard','Compact']);
 el.querySelector('form')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));expect(await p).toEqual(['Imported style']);
});
it('P13-097 form submit is ignored during composition and works after composition end',async()=>{
 const el=root(),p=dialog(el,'Nazwa',[{label:'Nazwa',value:'a'}]),input=el.querySelector('input')!,form=el.querySelector('form')!;
 input.dispatchEvent(new CompositionEvent('compositionstart',{bubbles:true}));input.value='tekst';
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));expect(form.isConnected).toBe(true);
 input.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true}));form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 expect(await p).toEqual(['tekst']);
});
