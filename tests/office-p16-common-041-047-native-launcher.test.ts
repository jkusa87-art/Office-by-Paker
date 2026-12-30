// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { initNativeOpen, NativeFileError, resolveNativeFile, sniffExt, targetForExt } from '../src/native';
import { mountLauncher } from '../src/launcher';
import { listRecent, removeRecent } from '../src/recent';
import { dialog } from '../src/ui';

vi.mock('../src/recent',()=>({getRecent:vi.fn(),listRecent:vi.fn().mockResolvedValue([]),removeRecent:vi.fn().mockResolvedValue(true)}));
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.unstubAllGlobals();vi.restoreAllMocks();vi.clearAllMocks();});
const root=()=>document.body.appendChild(document.createElement('main'));
const zip=async(files:Record<string,string>)=>{const z=new JSZip();for(const [p,v] of Object.entries(files))z.file(p,v);return z.generateAsync({type:'arraybuffer'});};
function drop(el:HTMLElement,file:File){const e=new Event('drop',{bubbles:true,cancelable:true});Object.defineProperty(e,'dataTransfer',{value:{files:[file]}});el.dispatchEvent(e);}
const recentItems=[
 {id:'d:a',name:'Zażółć.docx',target:'dokumenty',size:10,ts:10},
 {id:'s:b',name:'Budżet.xlsx',target:'tabele',size:20,ts:9},
 {id:'p:c',name:'Raport.pptx',target:'prezentacje',size:30,ts:8}
];
it('P16-041 imports native OpenDocument templates as fresh standard documents in the correct editor',async()=>{
 const el=root(),open=vi.fn();mountLauncher(el,open);const input=el.querySelector<HTMLInputElement>('#fileinput')!;
 for(const [suffix,standard,kind,target] of [['ott','odt','text','dokumenty'],['ots','ods','spreadsheet','tabele'],['otp','odp','presentation','prezentacje']]){
  expect(targetForExt(suffix.toUpperCase())).toBe(target);expect(input.accept.split(',')).toContain('.'+suffix);
  const bytes=await zip({mimetype:'application/vnd.oasis.opendocument.'+kind+'-template','content.xml':'<doc/>'});
  const f=new File([bytes],'sample.'+suffix);const resolved=await resolveNativeFile(f.name,bytes);
  expect([resolved?.file.name,resolved?.target]).toEqual(['sample.'+standard,target]);expect(new Uint8Array(await resolved!.file.arrayBuffer())).toEqual(new Uint8Array(bytes));
  drop(el,f);await vi.waitFor(()=>expect(open.mock.calls.at(-1)?.[0].name).toBe('sample.'+standard));expect(open.mock.calls.at(-1)?.[1]).toBe(target);
 }
 await expect(resolveNativeFile('fake.ott',new TextEncoder().encode('not a template').buffer)).rejects.toBeInstanceOf(NativeFileError);
});
it('P16-042 refuses contradictory native roots rather than opening the wrong editor',async()=>{
 const b=await zip({'word/document.xml':'<doc/>','xl/workbook.xml':'<book/>'});
 expect(await sniffExt(b)).toBeNull();await expect(resolveNativeFile('file.xlsx',b)).rejects.toThrow('sprzeczne');
 const mixed=await zip({'ppt/presentation.xml':'<p/>',mimetype:'application/vnd.oasis.opendocument.text'});
 await expect(resolveNativeFile('a.odt',mixed)).rejects.toThrow('sprzeczne');
 const el=root(),open=vi.fn();mountLauncher(el,open);drop(el,new File([b],'file.xlsx'));
 await vi.waitFor(()=>expect(el.querySelector('#msg')?.textContent).toContain('sprzeczne'));expect(open).not.toHaveBeenCalled();
});
it('P16-043 reports native open failures without losing the next queued OS request or exposing full paths',async()=>{
 const open=vi.fn(),onError=vi.fn(),log=vi.spyOn(console,'error').mockImplementation(()=>{});
 let receive!:(x:{name:string;data:Uint8Array})=>void;
 vi.stubGlobal('paker',{initialFile:async()=>({name:'C:/Private/nope.bin',data:new Uint8Array([0,2])}),onOpen:(f:typeof receive)=>{receive=f;}});
 await initNativeOpen(open,onError);expect(onError).toHaveBeenCalledExactlyOnceWith('Nieobsługiwany format pliku.');
 receive({name:'notes.txt',data:new TextEncoder().encode('ok')});await vi.waitFor(()=>expect(open).toHaveBeenCalledOnce());
 expect(open.mock.calls[0][0].name).toBe('notes.txt');expect(log).toHaveBeenCalled();
});
it('P16-044 searches recent file names case and Polish accent insensitively without reading or deleting files',async()=>{
 vi.mocked(listRecent).mockResolvedValueOnce(recentItems);const el=root(),open=vi.fn();mountLauncher(el,open);await Promise.resolve();
 const search=el.querySelector<HTMLInputElement>('#rsearch')!;
 search.value='ZAZOLC';search.dispatchEvent(new Event('input'));
 expect([...el.querySelectorAll<HTMLElement>('.rrow:not([hidden]) .ritem')].map(e=>e.title)).toEqual(['Zażółć.docx']);
 expect(el.querySelector('#rresult')?.textContent).toContain('1');search.value='absent';search.dispatchEvent(new Event('input'));
 expect(el.querySelector('#rresult')?.textContent).toContain('Nie znaleziono');expect(el.querySelectorAll('.rrow')).toHaveLength(3);
 search.value='';search.dispatchEvent(new Event('input'));expect(el.querySelectorAll('.rrow:not([hidden])')).toHaveLength(3);expect(open).not.toHaveBeenCalled();expect(removeRecent).not.toHaveBeenCalled();
});
it('P16-045 after successful clearing of recents returns keyboard focus to open file and resets filter',async()=>{
 vi.mocked(listRecent).mockResolvedValueOnce(recentItems);const el=root();mountLauncher(el,vi.fn());await Promise.resolve();
 const search=el.querySelector<HTMLInputElement>('#rsearch')!,clear=el.querySelector<HTMLButtonElement>('#rclear')!;
 search.value='raport';search.dispatchEvent(new Event('input'));clear.focus();clear.click();
 await vi.waitFor(()=>expect(el.querySelectorAll('.rrow')).toHaveLength(0));
 expect(document.activeElement).toBe(el.querySelector('#openfile'));expect(search.value).toBe('');expect(el.querySelector<HTMLElement>('#recent')!.hidden).toBeTruthy();
});
it('P16-046 generic dialog does not close or move focus on unflagged Escape/Tab while IME composition is active',async()=>{
 const el=root(),pending=dialog(el,'Nazwa',[{label:'Nazwa',value:'x'}]),input=el.querySelector('input')!;
 input.dispatchEvent(new CompositionEvent('compositionstart',{bubbles:true}));
 for(const key of ['Escape','Tab']){const event=new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true});input.dispatchEvent(event);expect(event.defaultPrevented).toBe(false);expect(input.isConnected).toBe(true);}
 input.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true}));input.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
 expect(await pending).toBeNull();
});
it('P16-047 refuses arbitrary and empty ZIP archives renamed to office files; still recognizes recoverable old ODF without mimetype',async()=>{
 for(const data of [await zip({'readme.txt':'not office'}),await zip({})]){
  expect(await sniffExt(data)).toBeNull();await expect(resolveNativeFile('fake.docx',data)).rejects.toThrow('Archiwum ZIP');
  const el=root(),open=vi.fn();mountLauncher(el,open);drop(el,new File([data],'fake.docx'));await vi.waitFor(()=>expect(el.querySelector('#msg')?.textContent).toContain('Archiwum ZIP'));expect(open).not.toHaveBeenCalled();
 }
 const recoverable=await zip({'content.xml':'<office:document-content/>'});
 expect((await resolveNativeFile('stary.odt',recoverable))?.file.name).toBe('stary.odt');
});
it('P16-048 recent documents can be sorted in both alphabetical directions and restored to opening order',async()=>{
 vi.mocked(listRecent).mockResolvedValueOnce(recentItems);const el=root();mountLauncher(el,vi.fn());await Promise.resolve();
 const sort=el.querySelector<HTMLSelectElement>('#rsort')!,names=()=>Array.from(el.querySelectorAll<HTMLElement>('.ritem'),e=>e.title);
 expect(names()).toEqual(['Zażółć.docx','Budżet.xlsx','Raport.pptx']);
 for(const [value,expected] of [['name',['Budżet.xlsx','Raport.pptx','Zażółć.docx']],['reverse',['Zażółć.docx','Raport.pptx','Budżet.xlsx']],['recent',['Zażółć.docx','Budżet.xlsx','Raport.pptx']]] as const){sort.value=value;sort.dispatchEvent(new Event('change'));expect(names()).toEqual(expected);}
});
it('P16-049 recent editor filter combines with name search and never removes other files',async()=>{
 vi.mocked(listRecent).mockResolvedValueOnce(recentItems);const el=root();mountLauncher(el,vi.fn());await Promise.resolve();
 const type=el.querySelector<HTMLSelectElement>('#rtype')!,search=el.querySelector<HTMLInputElement>('#rsearch')!;
 type.value='tabele';type.dispatchEvent(new Event('change'));expect(el.querySelector('.rrow:not([hidden]) .ritem')?.textContent).toContain('Budżet');expect(el.querySelectorAll('.rrow:not([hidden])')).toHaveLength(1);
 search.value='raport';search.dispatchEvent(new Event('input'));expect(el.querySelectorAll('.rrow:not([hidden])')).toHaveLength(0);
 type.value='';type.dispatchEvent(new Event('change'));expect(el.querySelector('.rrow:not([hidden]) .ritem')?.textContent).toContain('Raport');expect(el.querySelectorAll('.rrow')).toHaveLength(3);expect(removeRecent).not.toHaveBeenCalled();
});
it('P16-050 launcher responds to Ctrl/Cmd+O, not during IME or after navigating away',()=>{
 const el=root();mountLauncher(el,vi.fn());const click=vi.spyOn(el.querySelector<HTMLInputElement>('#fileinput')!,'click').mockImplementation(()=>{});
 const key=(extra:KeyboardEventInit)=>{const e=new KeyboardEvent('keydown',{key:'o',bubbles:true,cancelable:true,...extra});document.dispatchEvent(e);return e;};
 expect(key({ctrlKey:true}).defaultPrevented).toBe(true);expect(key({metaKey:true}).defaultPrevented).toBe(true);expect(key({ctrlKey:true,isComposing:true}).defaultPrevented).toBe(false);expect(key({ctrlKey:true,shiftKey:true}).defaultPrevented).toBe(false);expect(click).toHaveBeenCalledTimes(2);
 window.dispatchEvent(new Event('paker:leave'));expect(key({ctrlKey:true}).defaultPrevented).toBe(false);expect(click).toHaveBeenCalledTimes(2);
});
