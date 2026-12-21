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
    let close!: () => Promise<boolean>;
    const saveDocument = vi.fn().mockResolvedValue(false);
    vi.stubGlobal('paker',{onSaveBeforeClose:(cb:typeof close)=>{close=cb;},saveDocument});
    const root = document.body.appendChild(document.createElement('main'));
    await mount(root,null);
    const title = root.querySelector<HTMLInputElement>('#title')!;
    title.value = 'Raport';
    title.dispatchEvent(new Event('input'));
    expect(await close()).toBe(false);
    expect(saveDocument).toHaveBeenCalledWith('Raport.'+ext,expect.any(Uint8Array));
    saveDocument.mockRejectedValueOnce(new Error('disk'));
    expect(await close()).toBe(false);
    saveDocument.mockImplementationOnce(async () => { title.value='Nowy'; return true; });
    expect(await close()).toBe(false);
    saveDocument.mockResolvedValue(true);
    expect(await close()).toBe(true);
    window.dispatchEvent(new Event('paker:leave'));
    expect(close).toBeNull();
  });
}
