// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { mountShare } from '../src/share';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
  vi.unstubAllGlobals();
});
it('does not append a second PDF extension when sharing a document already named .PDF', async () => {
  const mock = {printers:vi.fn(),pdf:vi.fn().mockResolvedValue(new Uint8Array([1,2])),share:vi.fn().mockResolvedValue({copied:true})};
  vi.stubGlobal('paker',mock);
  const root = document.body.appendChild(document.createElement('main'));
  root.innerHTML='<div><button id="save"></button><div id="savemenu"><button data-fmt="docx">Word</button></div></div>';
  mountShare(root,()=>({name:'Raport.PDF',paper:{width:210,height:297},landscape:false,html:'raport'}),vi.fn());
  root.querySelector<HTMLButtonElement>('#share')!.click();
  const select=document.querySelector<HTMLSelectElement>('.sharedlg select')!;
  select.value='pdf';
  document.querySelector<HTMLButtonElement>('[data-t=gmail]')!.click();
  await vi.waitFor(()=>expect(mock.share).toHaveBeenCalledWith({name:'Raport.PDF',data:new Uint8Array([1,2]),target:'gmail'}));
});
