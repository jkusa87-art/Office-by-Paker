// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {printJob} from '../src/printing';
const pdf=vi.hoisted(()=>({getDocument:vi.fn(),GlobalWorkerOptions:{workerSrc:''}}));
vi.mock('pdfjs-dist',()=>pdf);
vi.mock('pdfjs-dist/build/pdf.worker.min.mjs?url',()=>({default:'worker'}));
const job={name:'Raport',paper:{width:210,height:297},landscape:false,html:'papier'};
function bridge(){const m={printers:vi.fn().mockResolvedValue({list:[{name:'A'}],def:'A',props:false}),pdf:vi.fn().mockRejectedValue(Error('preview unavailable')),print:vi.fn().mockResolvedValue({ok:false,reason:'offline'})};vi.stubGlobal('paker',m);return m;}
const fld=<T extends HTMLElement=HTMLInputElement>(s:string)=>document.querySelector<T>('[name='+s+']')!;
const submit=()=>document.querySelector('form.pd')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
const status=()=>document.querySelector<HTMLElement>('.pd-count')!;
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));localStorage.removeItem('obp.print.v1');vi.unstubAllGlobals();vi.clearAllMocks();});
it('P13-098 rejects noninteger or out-of-range copies even on a programmatic submit',async()=>{
 const m=bridge();await printJob(job);
 for(const value of ['1.5','0','100','']){fld('copies').value=value;submit();expect(status().textContent).toContain('od 1 do 99');expect(m.print).not.toHaveBeenCalled();}
 fld('copies').value='2';submit();await vi.waitFor(()=>expect(m.print).toHaveBeenCalledWith(expect.objectContaining({copies:2})));
});
it('P13-099 preview error is communicated through an accessible status region',async()=>{
 bridge();await printJob(job);expect(status().getAttribute('role')).toBe('status');expect(status().getAttribute('aria-live')).toBe('polite');expect(status().textContent).toContain('Nie udało się');
});
it('P13-100 old page count is not used after a new preview fails',async()=>{
 const m=bridge();m.pdf.mockResolvedValueOnce(new Uint8Array([0]));
 pdf.getDocument.mockReturnValueOnce({destroy:vi.fn(),promise:Promise.resolve({numPages:3,getPage:vi.fn().mockRejectedValue(Error('render'))})});
 await printJob(job);fld<HTMLSelectElement>('what').value='range';fld('range').value='4';submit();expect(status().textContent).toContain('ma 3');expect(m.print).not.toHaveBeenCalled();
 fld('bgr').checked=false;fld('bgr').dispatchEvent(new Event('change'));
 await vi.waitFor(()=>expect(status().textContent).toContain('Nie udało się przygotować'));submit();
 await vi.waitFor(()=>expect(m.print).toHaveBeenCalledWith(expect.objectContaining({pageRanges:[{from:3,to:3}]})));
});
