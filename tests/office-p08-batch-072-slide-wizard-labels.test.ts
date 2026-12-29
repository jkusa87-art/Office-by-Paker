import { afterEach,expect,it,vi } from 'vitest';
import { openSlideWizard } from '../src/slides/wizard';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();});
it('provides programmatic labels for every presentation wizard field and distinct microphone buttons',()=>{
  const root=document.body.appendChild(document.createElement('main'));
  openSlideWizard(root,[],vi.fn());
  const fields=root.querySelectorAll<HTMLInputElement|HTMLTextAreaElement|HTMLSelectElement>('form input,form select,form textarea');
  expect(fields).toHaveLength(6);
  for(const field of fields){
    const label=field.labels?.[0];
    expect(label?.textContent?.trim()).toBeTruthy();
    expect(label?.htmlFor).toBe(field.id);
    expect(field.parentElement?.querySelector('.wiz-mic')?.getAttribute('aria-label')).toContain(label!.textContent);
  }
  expect(new Set(Array.from(root.querySelectorAll('.wiz-mic'),b=>b.getAttribute('aria-label'))).size).toBe(6);
});
