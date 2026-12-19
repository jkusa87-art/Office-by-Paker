import { paperScale } from './pagination';
// Uchwyty zmiany rozmiaru zaznaczonego obrazu (przeciąganie rogów, proporcje zostają).
import type { Editor } from '@tiptap/core';
import { NodeSelection } from '@tiptap/pm/state';

export function mountImageResize(editor: Editor, maxW: () => number) {
  const box = document.createElement('div');
  box.className = 'imgbox'; box.hidden = true;
  box.innerHTML = ['nw', 'ne', 'sw', 'se'].map((d) => `<i class="imgh" data-d="${d}"></i>`).join('') + '<span class="imgtip"></span>';
  document.body.appendChild(box);
  const tip = box.querySelector<HTMLElement>('.imgtip')!;
  let dragging = false;

  const imgEl = (): HTMLImageElement | null => {
    if (editor.isDestroyed) return null; // po wyjściu z dokumentu
    const s = editor.state.selection;
    if (!(s instanceof NodeSelection) || s.node.type.name !== 'image') return null;
    const dom = editor.view.nodeDOM(s.from);
    return dom instanceof HTMLImageElement ? dom : dom instanceof HTMLElement ? dom.querySelector('img') : null;
  };
  const place = () => {
    const el = imgEl();
    if (!el || !el.isConnected) { box.hidden = true; return; }
    const r = el.getBoundingClientRect();
    if (r.width < 2 || r.bottom < 0 || r.top > innerHeight) { box.hidden = true; return; }
    box.hidden = false;
    Object.assign(box.style, { left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px' });
  };
  const sync = () => { if (!dragging) place(); };
  editor.on('selectionUpdate', sync); editor.on('transaction', sync); editor.on('blur', () => { /* zostaje widoczny */ });
  const sheet = editor.view.dom.closest('#sheet');
  sheet?.addEventListener('paperzoom', sync);
  editor.on('destroy', () => {
    window.removeEventListener('scroll', sync, true);
    window.removeEventListener('resize', sync);
    sheet?.removeEventListener('paperzoom', sync);
    box.remove();
  });
  window.addEventListener('scroll', sync, true); window.addEventListener('resize', sync);

  box.addEventListener('pointerdown', (ev) => {
    const h = (ev.target as HTMLElement).closest<HTMLElement>('.imgh'); const el = imgEl();
    if (!h || !el) return;
    ev.preventDefault(); ev.stopPropagation();
    dragging = true;
    const scale = paperScale(el);
    const r0 = el.getBoundingClientRect(), x0 = ev.clientX, w0 = r0.width / scale, sign = h.dataset.d!.endsWith('e') ? 1 : -1;
    const limit = Math.max(40, maxW() * 2);
    let w = w0;
    const mv = (m: PointerEvent) => {
      w = Math.max(24, Math.min(limit, w0 + sign * (m.clientX - x0) / scale));
      el.style.width = w + 'px'; el.style.height = 'auto';
      const r = el.getBoundingClientRect();
      Object.assign(box.style, { left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px' });
      tip.textContent = Math.round((w / maxW()) * 100) + '%';
    };
    const up = () => {
      document.removeEventListener('pointermove', mv); document.removeEventListener('pointerup', up);
      dragging = false; tip.textContent = '';
      el.style.width = ''; el.style.height = '';
      editor.chain().focus().updateAttributes('image', { width: Math.round(w), height: null }).run();
      requestAnimationFrame(place);
    };
    document.addEventListener('pointermove', mv); document.addEventListener('pointerup', up);
  });
}
