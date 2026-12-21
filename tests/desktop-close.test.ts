import { afterEach, expect, it, vi } from 'vitest';
import { mountSheets } from '../src/sheets/sheetapp';
import { mountSlides } from '../src/slides/slideapp';
import { mountWriter } from '../src/writer/writer';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  localStorage.clear();
  vi.unstubAllGlobals();
});

for (const [ext, mount] of [['docx',mountWriter],['xlsx',mountSheets],['pptx',mountSlides]] as const) {
  it('only closes after confirmed '+ext+' save and checks newer edits', async () => {
    vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
    vi.stubGlobal('ResizeObserver', class { observe() {} disconnect() {} });
    let close!: (discard?:boolean) => Promise<boolean>;
    const saveDocument = vi.fn().mockResolvedValue(false);
    vi.stubGlobal('paker',{onSaveBeforeClose:(cb:typeof close)=>{close=cb;},saveDocument});
    const root = document.body.appendChild(document.createElement('main'));
    await mount(root,null);
    const title = root.querySelector<HTMLInputElement>('#title')!;
    title.value = 'Raport';
    title.dispatchEvent(new Event('input'));
    expect(await close()).toBe(false);
    expect(saveDocument).toHaveBeenCalledWith('Raport.'+ext,expect.any(Uint8Array),expect.any(String),true);
    saveDocument.mockRejectedValueOnce(new Error('disk'));
    expect(await close()).toBe(false);
    saveDocument.mockImplementationOnce(async () => { title.value='Nowy'; return true; });
    expect(await close()).toBe(false);
    saveDocument.mockResolvedValue(true);
    expect(await close()).toBe(true);
    title.value = 'Pominięty';
    title.dispatchEvent(new Event('input'));
    window.dispatchEvent(new Event('pagehide'));
    expect(await close(true)).toBe(true);
    window.dispatchEvent(new Event('pagehide'));
    expect(Object.keys(localStorage).filter(k=>k.includes('.draft.'))).toEqual([]);
    expect(saveDocument).toHaveBeenCalledTimes(4);
    window.dispatchEvent(new Event('paker:leave'));
    expect(close).toBeNull();
  });
}

it('separates Save As, repeated Save and a new document with the same title', async () => {
  const {documentSaves} = await import('../src/ui');
  const saveDocument = vi.fn().mockResolvedValue(true);
  vi.stubGlobal('paker',{saveDocument});
  const saves = documentSaves();
  const write = () => saves.writer(true)('Test.docx','data','text/plain');
  await saves.writer(false)('Test.docx','data','text/plain');
  await write();
  const stale = saves.writer(true);
  saves.reset();
  expect(await stale('Test.docx','data','text/plain')).toBe(false);
  await write();
  expect(saveDocument.mock.calls.map(args=>args[3])).toEqual([false,true,true]);
  expect(saveDocument.mock.calls[0][2]).toBe(saveDocument.mock.calls[1][2]);
  expect(saveDocument.mock.calls[1][2]).not.toBe(saveDocument.mock.calls[2][2]);
});
