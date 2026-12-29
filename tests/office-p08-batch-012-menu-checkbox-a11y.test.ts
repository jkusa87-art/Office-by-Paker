// @vitest-environment jsdom
import {it,expect,afterEach,vi} from 'vitest';
import {mountMenuBar,item} from '../src/menubar';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();});
it('P08-012 exposes checked and unchecked menu toggles to assistive technology, including search',()=>{
  let checked=true;
  const root=document.body.appendChild(document.createElement('main')),toolbar=root.appendChild(document.createElement('div'));
  const plain=vi.fn();
  mountMenuBar(toolbar,[['Widok',[item('Linie siatki',()=>{checked=!checked;},'',{checked:()=>checked}),item('Drukuj',plain)]]]);
  const trigger=root.querySelector<HTMLButtonElement>('[data-m="0"]')!;
  const toggle=()=>document.querySelector<HTMLButtonElement>('.menupop [role="menuitemcheckbox"]')!;
  trigger.click();
  expect(toggle().getAttribute('aria-checked')).toBe('true');
  expect(toggle().querySelector('i')?.getAttribute('aria-hidden')).toBe('true');
  expect(document.querySelector('.menupop [role="menuitem"]')?.textContent).toContain('Drukuj');
  expect(document.querySelector('.menupop [role="menuitem"]')?.hasAttribute('aria-checked')).toBe(false);
  toggle().click();expect(checked).toBe(false);
  trigger.click();expect(toggle().getAttribute('aria-checked')).toBe('false');trigger.click();
  const search=root.querySelector<HTMLInputElement>('.menusearch')!;
  search.value='linie siatki';search.dispatchEvent(new Event('input',{bubbles:true}));
  expect(toggle().getAttribute('aria-checked')).toBe('false');
  toggle().click();expect(checked).toBe(true);
  search.value='linie siatki';search.dispatchEvent(new Event('input',{bubbles:true}));
  expect(toggle().getAttribute('aria-checked')).toBe('true');
});
