// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { pdfOf } from '../src/printing';

const base = {name:'Test',paper:{width:210,height:297},landscape:false};
afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  vi.unstubAllGlobals();
});

it('prevents a concurrent PDF from replacing the document snapshot, and discards a late result on navigation', async () => {
  let finish!: (data:Uint8Array) => void;
  const pdf = vi.fn().mockImplementationOnce(() => new Promise<Uint8Array>(r => { finish = r; }))
    .mockResolvedValue(new Uint8Array([9]));
  vi.stubGlobal('paker',{printers:vi.fn(),pdf});
  const first = pdfOf({...base,html:'pierwszy'});
  const stopped = expect(first).rejects.toThrow('Przerwano');
  await vi.waitFor(() => expect(pdf).toHaveBeenCalledOnce());
  await expect(pdfOf({...base,html:'drugi'})).rejects.toThrow('Inny wydruk');
  expect(document.querySelector('#print-root')?.textContent).toBe('pierwszy');
  window.dispatchEvent(new Event('paker:leave'));
  finish(new Uint8Array([1]));
  await stopped;
  expect(document.querySelector('#print-root')).toBeNull();
  expect(await pdfOf({...base,html:'nowy'})).toEqual(new Uint8Array([9]));
});

it('tracks a Writer print job with no generated print-root', async () => {
  let finish!: (data:Uint8Array) => void;
  const pdf = vi.fn().mockImplementationOnce(() => new Promise<Uint8Array>(r => { finish = r; }));
  vi.stubGlobal('paker',{printers:vi.fn(),pdf});
  const first = pdfOf(base);
  await vi.waitFor(()=>expect(pdf).toHaveBeenCalledOnce());
  await expect(pdfOf({...base,html:'arkusz'})).rejects.toThrow('Inny wydruk');
  finish(new Uint8Array([1]));
  expect(await first).toEqual(new Uint8Array([1]));
});
