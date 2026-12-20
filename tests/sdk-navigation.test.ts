import { describe, expect, it, vi } from 'vitest';
import { closeSdkSettings } from '../src/navigation';
describe('Paker SDK Android Back', () => {
  it('closes SDK settings through its real close control and preserves the document', () => {
    const root = document.createElement('main');
    root.innerHTML = '<div id="editor">Niezapisany dokument</div><div class="modal-bg"><button>Leave</button></div><div id="paker-set"><button class="ps-x">Close</button></div>';
    const leave = vi.fn(); root.querySelector('.modal-bg button')!.addEventListener('click',leave);
    const close = vi.fn(() => root.querySelector('#paker-set')!.remove());
    root.querySelector('.ps-x')!.addEventListener('click', close);
    expect(closeSdkSettings(root)).toBe(true);
    expect(close).toHaveBeenCalledOnce(); expect(leave).not.toHaveBeenCalled();
    expect(root.querySelector('#editor')!.textContent).toBe('Niezapisany dokument');
    expect(closeSdkSettings(root)).toBe(false);
  });
  it('does not click unrelated close controls', () => {
    const root = document.createElement('main');
    root.innerHTML='<button class="ps-x">Other</button>';
    const fn=vi.fn();root.querySelector('button')!.addEventListener('click',fn);
    expect(closeSdkSettings(root)).toBe(false);expect(fn).not.toHaveBeenCalled();
  });
});
