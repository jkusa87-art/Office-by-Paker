import { afterEach, expect, it, vi } from 'vitest';
import { parseRanges, printJob } from '../src/printing';

const job = { name:'Raport.PDF', paper:{width:210,height:297}, landscape:false, html:'papier', pdfHtml:'plik' };
const button = (x:string) => document.querySelector<HTMLButtonElement>('[data-x='+x+']')!;
const content = () => document.querySelector('#print-root')?.textContent;
const message = () => document.querySelector('.pd-count')?.textContent;
function bridge() {
  const mock = {
    printers:vi.fn().mockResolvedValue({list:[{name:'A'}],def:'A',props:true}),
    pdf:vi.fn().mockRejectedValue(new Error()),
    print:vi.fn().mockResolvedValue({ok:false,reason:'offline'}),
    savePdf:vi.fn().mockRejectedValue(new Error()),
    printerProps:vi.fn().mockResolvedValue(false)
  };
  vi.stubGlobal('paker',mock);
  return mock;
}
afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  vi.unstubAllGlobals();
  localStorage.removeItem('obp.print.v1');
});

it('normalizes overlapping ranges and rejects malformed or unsafe input', () => {
  expect(parseRanges('4—6; 2-4,2',10)).toEqual([{from:1,to:5}]);
  for (const bad of ['1,,2','3;', '9'.repeat(400)]) expect(parseRanges(bad,0)).toBeNull();
});
it('keeps PDF available after printer enumeration failure and restores paper layout on error', async () => {
  const m = bridge();
  localStorage.setItem('obp.print.v1','null');
  m.printers.mockRejectedValue(new Error());
  m.savePdf.mockImplementation(async () => { expect(content()).toBe('plik'); throw new Error(); });
  await printJob(job);
  document.querySelector<HTMLInputElement>('[name=bgr]')!.checked = false;
  button('pdf').click();
  await vi.waitFor(() => expect(message()).toContain('zapisać'));
  expect(m.savePdf).toHaveBeenCalledWith('Raport.PDF',false);
  expect(content()).toBe('papier');
  expect(button('pdf').disabled).toBe(false);
});
it('prevents duplicate jobs and supports retry after IPC failure', async () => {
  const m = bridge();
  m.print.mockRejectedValueOnce(new Error());
  await printJob(job);
  button('print').click();
  button('system').click();
  await vi.waitFor(() => expect(message()).toContain('wysłać'));
  expect(m.print).toHaveBeenCalledTimes(1);
  button('system').click();
  await vi.waitFor(() => expect(message()).toBe('offline'));
  button('props').click();
  await vi.waitFor(() => expect(message()).toContain('właściwości'));
  m.print.mockResolvedValue({ok:true});
  button('print').click();
  await vi.waitFor(() => expect(content()).toBeUndefined());
});
it('does not reinsert a print sheet after leaving during save', async () => {
  const m = bridge();
  let finish!: (ok:boolean)=>void;
  m.savePdf.mockReturnValue(new Promise<boolean>(resolve => { finish = resolve; }));
  await printJob(job);
  button('pdf').click();
  await vi.waitFor(() => expect(content()).toBe('plik'));
  window.dispatchEvent(new Event('paker:leave'));
  finish(false);
  await new Promise(resolve => setTimeout(resolve,0));
  expect(content()).toBeUndefined();
});
it('blocks empty generated pages without blocking the writer', async () => {
  bridge();
  await expect(printJob({...job,html:''})).rejects.toThrow('Brak widocznej');
  await printJob({...job,html:undefined});
  expect(button('pdf')).toBeTruthy();
});

const pdf = vi.hoisted(() => ({ getDocument:vi.fn(), GlobalWorkerOptions:{workerSrc:''} }));
vi.mock('pdfjs-dist', () => pdf);
vi.mock('pdfjs-dist/build/pdf.worker.min.mjs?url', () => ({default:'worker'}));
it('uses PDF metadata for ranges and releases a failed renderer', async () => {
  const m = bridge();
  m.pdf.mockResolvedValue(new Uint8Array([0]));
  const destroy = vi.fn();
  pdf.getDocument.mockReturnValue({destroy,promise:Promise.resolve({numPages:3,getPage:vi.fn().mockRejectedValue(new Error())})});
  await printJob(job);
  expect(destroy).toHaveBeenCalledOnce();
  document.querySelector<HTMLSelectElement>('[name=what]')!.value = 'range';
  document.querySelector<HTMLInputElement>('[name=range]')!.value = '4';
  button('print').click();
  expect(message()).toContain('ma 3');
  expect(m.print).not.toHaveBeenCalled();
});
it('ignores a late printer list after leaving the document', async () => {
  bridge();
  const pending = printJob(job);
  window.dispatchEvent(new Event('paker:leave'));
  await pending;
  expect(content()).toBeUndefined();
  expect(button('print')).toBeNull();
});
