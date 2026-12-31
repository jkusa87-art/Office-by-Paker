// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {printJob} from '../src/printing';

const pdf=vi.hoisted(()=>({getDocument:vi.fn(),GlobalWorkerOptions:{workerSrc:''}}));
vi.mock('pdfjs-dist',()=>pdf);
vi.mock('pdfjs-dist/build/pdf.worker.min.mjs?url',()=>({default:'worker'}));
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem('obp.print.v1');vi.restoreAllMocks();vi.unstubAllGlobals();vi.resetAllMocks();});

it('P18-100 does not reject or truncate explicit print ranges based only on an unverified PDF marker count',async()=>{
  // Marker count is one. A failed PDF parser does not prove that the real
  // printable document has one page, so the system bridge must get the
  // actual range the user requested without clipping it.
  const mock={
    printers:vi.fn().mockResolvedValue({list:[{name:'A',displayName:'A'}],def:'A',props:false}),
    pdf:vi.fn().mockResolvedValue(new TextEncoder().encode('%PDF-1.7\n/Type /Page')),
    print:vi.fn().mockResolvedValue({ok:false,reason:'offline'}),
  };
  vi.stubGlobal('paker',mock);
  pdf.getDocument.mockImplementation(()=>({destroy:vi.fn(),promise:Promise.reject(Error('parser unavailable'))}));
  await printJob({name:'Raport',paper:{width:210,height:297},landscape:false,html:'papier'});
  const form=document.querySelector<HTMLFormElement>('form.pd')!;
  const what=form.querySelector<HTMLSelectElement>('[name=what]')!;
  const range=form.querySelector<HTMLInputElement>('[name=range]')!;
  what.value='range';what.dispatchEvent(new Event('change'));
  range.value='2-3';
  form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  await vi.waitFor(()=>expect(mock.print).toHaveBeenCalledWith(expect.objectContaining({pageRanges:[{from:1,to:2}]})));
  expect(range.hasAttribute('aria-invalid')).toBe(false);
});
