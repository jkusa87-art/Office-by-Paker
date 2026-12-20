import { afterEach, expect, it, vi } from 'vitest';
import { mountSaveMenu } from '../src/menubar';

function setup() {
  document.body.innerHTML = '<div><button id="save">Save</button><div id="savemenu"><button>A</button><button disabled>B</button><button hidden>C</button><button>D</button></div></div><input>';
  const trigger = document.querySelector('button')!;
  const menu = document.getElementById('savemenu')!;
  const buttons = menu.querySelectorAll('button');
  mountSaveMenu(trigger, menu);
  trigger.focus();
  const key = (key: string) => document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles:true }));
  return { trigger, menu, buttons, key };
}
afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();
});

it('navigates available formats and returns focus on Escape', () => {
  const { trigger, buttons, key, menu } = setup();
  key('ArrowUp');
  expect(document.activeElement).toBe(buttons[3]);
  key('ArrowDown');
  expect(document.activeElement).toBe(buttons[0]);
  key('ArrowDown');
  expect(document.activeElement).toBe(buttons[3]);
  key('Home');
  expect(document.activeElement).toBe(buttons[0]);
  key('End');
  expect(document.activeElement).toBe(buttons[3]);
  key('Escape');
  expect(document.activeElement).toBe(trigger);
  expect(menu.classList.contains('open')).toBe(false);
  expect(trigger.getAttribute('aria-expanded')).toBe('false');
});

it('limits height to the viewport and closes on selection, focus exit and resize', () => {
  const { trigger, menu, buttons } = setup();
  menu.getBoundingClientRect = () => ({ top: innerHeight - 130 } as DOMRect);
  trigger.click();
  expect(menu.style.maxHeight).toBe('122px');
  const save = vi.fn();
  buttons[0].addEventListener('click', save);
  buttons[0].click();
  expect(save).toHaveBeenCalledOnce();
  expect(trigger.getAttribute('aria-expanded')).toBe('false');
  trigger.click();
  document.querySelector('input')!.focus();
  expect(menu.classList.contains('open')).toBe(false);
  trigger.click();
  window.dispatchEvent(new Event('resize'));
  expect(menu.classList.contains('open')).toBe(false);
});
