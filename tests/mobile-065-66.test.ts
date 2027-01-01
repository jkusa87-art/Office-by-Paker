import { expect, it } from 'vitest';
import { mountMobile } from '../src/mobile';
it('pozycje menu na telefonie pokazują się tylko wtedy, gdy mają sens', () => {
  const root = document.createElement('div'); root.innerHTML = '<div class="writer"><div class="topbar"></div></div>'; document.body.append(root);
  let on = false, ran = 0;
  mountMobile(root, { bar: [], more: [], save: () => {}, insert: [['Wstaw', null], ['Zawsze', () => {}], ['Czasem', () => { ran++; }, () => on]] });
  const open = () => { root.querySelector<HTMLButtonElement>('button[title="Wstaw"]')!.click(); return Array.from(document.querySelectorAll<HTMLButtonElement>('.m-sheet-bg button')); };
  expect(open().map((b) => b.textContent)).not.toContain('Czasem'); on = true;
  const b = open().find((x) => x.textContent === 'Czasem')!; expect(b).toBeTruthy(); b.click(); expect(ran).toBe(1);
});
