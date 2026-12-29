import { afterEach,expect,it,vi } from 'vitest';
import { ask } from '../src/ai/core';
import { openSlideWizard } from '../src/slides/wizard';

vi.mock('../src/ai/core',async importOriginal=>{
  const actual=await importOriginal<typeof import('../src/ai/core')>();
  return {...actual,ask:vi.fn(),loadAiSettings:()=>({...actual.defaultSettings(),consent:true})};
});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.clearAllMocks();});
it('keeps the presentation wizard open if AI returns a different slide count, then accepts the requested count',async()=>{
  const root=document.body.appendChild(document.createElement('main')),apply=vi.fn();
  openSlideWizard(root,[],apply);
  root.querySelector<HTMLInputElement>('#p-topic')!.value='Oferta';
  root.querySelector<HTMLInputElement>('#p-n')!.value='2';
  const ai=root.querySelector<HTMLButtonElement>('[data-x=ai]')!;
  const slide={title:'Slajd',bullets:['Treść']};

  vi.mocked(ask).mockResolvedValueOnce(JSON.stringify({slides:[slide]}));
  ai.click();
  await vi.waitFor(()=>{
    expect(ai.disabled).toBe(false);
    expect(root.querySelector('.toast')?.textContent).toContain('zamiast 2');
  });
  expect(apply).not.toHaveBeenCalled();
  expect(root.querySelector('#p-n')).not.toBeNull();

  vi.mocked(ask).mockResolvedValueOnce(JSON.stringify({slides:[slide,slide]}));
  ai.click();
  await vi.waitFor(()=>expect(apply).toHaveBeenCalledTimes(1));
  expect(apply.mock.calls[0][0].slides).toHaveLength(2);
  expect(root.querySelector('#p-n')).toBeNull();
});
