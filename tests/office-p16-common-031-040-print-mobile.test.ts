// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {printJob,filterPageRanges} from '../src/printing';
import {mountMobile} from '../src/mobile';

const pdf=vi.hoisted(()=>({getDocument:vi.fn(),GlobalWorkerOptions:{workerSrc:''}}));
vi.mock('pdfjs-dist',()=>pdf);
vi.mock('pdfjs-dist/build/pdf.worker.min.mjs?url',()=>({default:'worker'}));
const job={name:'Raport',paper:{width:210,height:297},landscape:false,html:'papier'};
const fld=<T extends HTMLElement=HTMLInputElement>(s:string)=>document.querySelector<T>('[name='+s+']')!;
const btn=(s:string)=>document.querySelector<HTMLButtonElement>('[data-x='+s+']')!;
const status=()=>document.querySelector<HTMLElement>('.pd-count')!;
const submit=()=>document.querySelector('form.pd')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
function bridge(list=[{name:'A',displayName:'A'}],props=true){
 const m={printers:vi.fn().mockResolvedValue({list,def:list[0]?.name??'',props}),pdf:vi.fn().mockRejectedValue(Error('preview unavailable')),print:vi.fn().mockResolvedValue({ok:false,reason:'offline'}),savePdf:vi.fn().mockResolvedValue(false),printerProps:vi.fn().mockResolvedValue(false)};
 vi.stubGlobal('paker',m);return m;
}
function preview(m:ReturnType<typeof bridge>,n:number){
 m.pdf.mockResolvedValue(new Uint8Array([0]));
 vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockReturnValue({} as CanvasRenderingContext2D);
 pdf.getDocument.mockReturnValue({destroy:vi.fn(),promise:Promise.resolve({numPages:n,getPage:vi.fn().mockResolvedValue({getViewport:()=>({width:200,height:300}),render:()=>({promise:Promise.resolve()})})})});
}
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem('obp.print.v1');vi.restoreAllMocks();vi.unstubAllGlobals();vi.resetAllMocks();});
it('P16-031 prints only odd/even pages of the chosen range, with confirmed PDF metadata and bounded IPC',async()=>{
 expect(filterPageRanges(undefined,5,'odd')).toEqual([{from:0,to:0},{from:2,to:2},{from:4,to:4}]);
 expect(filterPageRanges(undefined,5,'even')).toEqual([{from:1,to:1},{from:3,to:3}]);
 expect(filterPageRanges(undefined,0,'odd')).toBeNull();expect(filterPageRanges(undefined,999999,'even')).toBeNull();
 const m=bridge();preview(m,5);await printJob(job);
 fld<HTMLSelectElement>('what').value='range';fld('what').dispatchEvent(new Event('change'));
 fld('range').value='2-5';fld<HTMLSelectElement>('parity').value='even';submit();
 await vi.waitFor(()=>expect(m.print).toHaveBeenCalledWith(expect.objectContaining({pageRanges:[{from:1,to:1},{from:3,to:3}]})));
 await vi.waitFor(()=>expect(btn('print').disabled).toBe(false));
 m.print.mockClear();m.pdf.mockRejectedValue(Error('preview unavailable'));fld('bgr').dispatchEvent(new Event('change'));
 await vi.waitFor(()=>expect(status().textContent).toContain('Nie udało się przygotować'));submit();
 expect(m.print).not.toHaveBeenCalled();expect(status().textContent).toContain('poprawny podgląd');
});
it('P16-032 a preview page can be chosen by keyboard, without sending a print job until confirmation',async()=>{
 const m=bridge();preview(m,3);await printJob(job);
 const page=document.querySelector<HTMLElement>('canvas[data-page="2"]')!;
 expect(page.getAttribute('aria-label')).toContain('2');expect(page.tabIndex).toBe(0);
 fld<HTMLSelectElement>('parity').value='odd';page.focus();
 page.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
 expect(m.print).not.toHaveBeenCalled();expect(fld('what').value).toBe('range');expect(fld('range').value).toBe('2');expect(fld('parity').value).toBe('all');expect(document.activeElement).toBe(fld('range'));
 submit();await vi.waitFor(()=>expect(m.print).toHaveBeenCalledWith(expect.objectContaining({pageRanges:[{from:1,to:1}]})));
 await vi.waitFor(()=>expect(btn('print').disabled).toBe(false));page.click();expect(fld('range').value).toBe('2');
});
it('P16-033 refreshes printers without closing the dialog, keeps selection on failure and selects a new device',async()=>{
 const m=bridge();await printJob(job);
 m.printers.mockResolvedValueOnce({list:[{name:'B',displayName:'Nowa'}],def:'B',props:false});btn('refresh').click();
 await vi.waitFor(()=>expect(fld('device').value).toBe('B'));expect(btn('props').hidden).toBe(true);
 m.printers.mockRejectedValueOnce(Error('temporary'));btn('refresh').click();
 await vi.waitFor(()=>expect(status().textContent).toContain('dotychczasowa lista'.replace(/^d/,'D')));
 expect(fld('device').value).toBe('B');expect(btn('print').disabled).toBe(false);
});
it('P16-034 no printer disables direct print and properties without blocking PDF, then refresh restores printing',async()=>{
 const m=bridge([]);await printJob(job);
 expect(fld('device').disabled).toBe(true);expect(btn('print').disabled).toBe(true);expect(btn('props').disabled).toBe(true);expect(btn('pdf').disabled).toBe(false);
 submit();expect(m.print).not.toHaveBeenCalled();btn('pdf').click();await vi.waitFor(()=>expect(m.savePdf).toHaveBeenCalled());
 await vi.waitFor(()=>expect(btn('pdf').disabled).toBe(false));expect(btn('print').disabled).toBe(true);
 m.printers.mockResolvedValueOnce({list:[{name:'X',displayName:'X'}],def:'missing',props:true});btn('refresh').click();
 await vi.waitFor(()=>expect(btn('print').disabled).toBe(false));expect(fld('device').value).toBe('X');
});
it('P16-035 exposes the range input only for selected pages, focuses invalid ranges and clears the invalid status when corrected',async()=>{
 const m=bridge();await printJob(job);const range=fld('range');
 expect(range.hidden).toBe(true);expect(range.disabled).toBe(true);expect(range.getAttribute('aria-label')).toContain('Zakres');
 fld<HTMLSelectElement>('what').value='range';fld('what').dispatchEvent(new Event('change'));
 expect(range.hidden).toBe(false);expect(range.disabled).toBe(false);expect(document.activeElement).toBe(range);
 range.value='3-1';submit();expect(m.print).not.toHaveBeenCalled();expect(range.getAttribute('aria-invalid')).toBe('true');expect(document.activeElement).toBe(range);
 range.value='1';range.dispatchEvent(new Event('input'));expect(range.hasAttribute('aria-invalid')).toBe(false);
 fld<HTMLSelectElement>('what').value='all';fld('what').dispatchEvent(new Event('change'));expect(range.hidden&&range.disabled).toBe(true);
});
it('P16-036 remembers pages-per-sheet, collating and backgrounds but never the previous number of copies',async()=>{
 const m=bridge();await printJob(job);
 fld<HTMLSelectElement>('pps').value='4';fld('collate').checked=false;fld('bgr').checked=false;fld('copies').value='3';submit();
 await vi.waitFor(()=>expect(m.print).toHaveBeenCalledWith(expect.objectContaining({pagesPerSheet:4,collate:false,printBackground:false,copies:3})));
 await vi.waitFor(()=>expect(btn('print').disabled).toBe(false));await printJob(job);expect(fld('pps').value).toBe('4');expect(fld('collate').checked).toBe(false);expect(fld('bgr').checked).toBe(false);expect(fld('copies').value).toBe('1');
});
it('P16-037 printer properties are serialized with printing, cannot open twice and leave controls usable after failure',async()=>{
 const m=bridge();let finish!:(ok:boolean)=>void;m.printerProps.mockReturnValue(new Promise<boolean>(resolve=>{finish=resolve}));await printJob(job);
 btn('props').click();await vi.waitFor(()=>expect(m.printerProps).toHaveBeenCalledOnce());
 btn('props').click();btn('system').click();submit();expect(m.print).not.toHaveBeenCalled();expect(m.printerProps).toHaveBeenCalledOnce();
 finish(false);await vi.waitFor(()=>expect(btn('print').disabled).toBe(false));expect(status().textContent).toContain('właściwości drukarki');
});
function mobile(){
 vi.stubGlobal('matchMedia',()=>({matches:true,addEventListener:vi.fn(),removeEventListener:vi.fn()}));
 const root=document.body.appendChild(document.createElement('main'));root.innerHTML='<div class="writer"><div class="topbar"><button id="undo">Undo</button><button id="redo">Redo</button></div><div class="toolbar"><input id="ink" type="color" value="#111111"><select id="font"><option>A</option><option>B</option></select><select id="size"><option>10</option><option>12</option></select></div></div>';
 mountMobile(root,{bar:[{color:'ink',label:'Kolor',title:'Kolor'},{select:'font',title:'Czcionka'},{step:'size',dir:1,label:'+',title:'Większa'}],insert:[],more:[],save:vi.fn()});
 return {root,ink:root.querySelector<HTMLInputElement>('#ink')!,font:root.querySelector<HTMLSelectElement>('#font')!,size:root.querySelector<HTMLSelectElement>('#size')!,inkProxy:root.querySelector<HTMLInputElement>('.m-color input')!,fontProxy:root.querySelector<HTMLSelectElement>('.m-select')!,step:root.querySelector<HTMLButtonElement>('.m-bar button[title=Większa]')!};
}
it('P16-038 a hidden source color control cannot be invoked through the stale mobile clone and is hidden until restored',async()=>{
 const d=mobile(),action=vi.fn();d.ink.addEventListener('input',action);d.ink.hidden=true;d.inkProxy.value='#ff0000';d.inkProxy.dispatchEvent(new Event('input'));expect(d.ink.value).toBe('#111111');expect(action).not.toHaveBeenCalled();
 await vi.waitFor(()=>expect(d.inkProxy.disabled).toBe(true));expect(d.inkProxy.closest<HTMLElement>('label')!.hidden).toBe(true);
 d.ink.hidden=false;await vi.waitFor(()=>expect(d.inkProxy.disabled).toBe(false));d.inkProxy.value='#222222';d.inkProxy.dispatchEvent(new Event('input'));expect(d.ink.value).toBe('#222222');expect(action).toHaveBeenCalledOnce();
});
it('P16-039 a hidden source select cannot change formatting via a stale mobile select and mirrors hidden state',async()=>{
 const d=mobile(),action=vi.fn();d.font.addEventListener('change',action);d.font.hidden=true;d.fontProxy.value='B';d.fontProxy.dispatchEvent(new Event('change'));expect(d.font.value).toBe('A');expect(action).not.toHaveBeenCalled();await vi.waitFor(()=>expect(d.fontProxy.hidden&&d.fontProxy.disabled).toBe(true));
 d.font.hidden=false;await vi.waitFor(()=>expect(d.fontProxy.disabled).toBe(false));d.fontProxy.value='B';d.fontProxy.dispatchEvent(new Event('change'));expect(d.font.value).toBe('B');expect(action).toHaveBeenCalledOnce();
});
it('P16-040 stepping font sizes on a hidden source is blocked immediately and the step proxy disappears until restored',async()=>{
 const d=mobile(),action=vi.fn();d.size.addEventListener('change',action);d.size.hidden=true;d.step.click();expect(d.size.value).toBe('10');expect(action).not.toHaveBeenCalled();await vi.waitFor(()=>expect(d.step.hidden&&d.step.disabled).toBe(true));
 d.size.hidden=false;await vi.waitFor(()=>expect(d.step.disabled).toBe(false));d.step.click();expect(d.size.value).toBe('12');expect(action).toHaveBeenCalledOnce();
});
