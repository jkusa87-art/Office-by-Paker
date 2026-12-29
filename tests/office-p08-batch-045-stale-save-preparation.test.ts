// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { documentSaves } from '../src/ui';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

it('does not send an obsolete save to the desktop bridge after preparing the bytes', async () => {
  let finish!: (data:ArrayBuffer)=>void;
  vi.spyOn(Blob.prototype,'arrayBuffer').mockImplementationOnce(()=>new Promise<ArrayBuffer>(resolve=>{finish=resolve;}));
  const saveDocument=vi.fn().mockResolvedValue(true);
  vi.stubGlobal('paker',{saveDocument});
  const saves=documentSaves();
  const old=saves.writer(true);
  const pending=old('Raport.docx','old','text/plain');
  saves.reset();
  finish(new Uint8Array([1]).buffer);
  expect(await pending).toBe(false);
  expect(saveDocument).not.toHaveBeenCalled();
  expect(await saves.writer(true)('Raport.docx','new','text/plain')).toBe(true);
  expect(saveDocument).toHaveBeenCalledOnce();
});
