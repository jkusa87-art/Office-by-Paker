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
  let cancelDrag: (()=>void) | undefined;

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
  const transaction = () => { if (dragging) cancelDrag?.(); else place(); };
  editor.on('selectionUpdate', sync); editor.on('transaction', transaction);
  const sheet = editor.view.dom.closest('#sheet');
  sheet?.addEventListener('paperzoom', sync);
  editor.on('destroy', () => {
    cancelDrag?.();
    window.removeEventListener('scroll', sync, true);
    window.removeEventListener('resize', sync);
    sheet?.removeEventListener('paperzoom', sync);
    box.remove();
  });
  window.addEventListener('scroll', sync, true); window.addEventListener('resize', sync);

  box.addEventListener('pointerdown', (ev) => {
    const h = (ev.target as HTMLElement).closest<HTMLElement>('.imgh'); const el = imgEl();
    if (!h || !el || !editor.isEditable || ev.button !== 0 || dragging) return;
    ev.preventDefault(); ev.stopPropagation();
    const selection=editor.state.selection as NodeSelection;
    const pos=selection.from, node=selection.node, pointer=ev.pointerId;
    dragging = true;
    const scale = paperScale(el);
    const r0 = el.getBoundingClientRect(), x0 = ev.clientX, w0 = r0.width / scale, sign = h.dataset.d!.endsWith('e') ? 1 : -1;
    const limit = Math.max(40, maxW() * 2);
    const originalWidth=el.style.getPropertyValue('width'), originalHeight=el.style.getPropertyValue('height');
    const widthPriority=el.style.getPropertyPriority('width'), heightPriority=el.style.getPropertyPriority('height');
    let w = w0, moved=false;
    const active=()=>!editor.isDestroyed&&editor.isEditable&&el.isConnected&&editor.state.selection instanceof NodeSelection&&
      editor.state.selection.from===pos&&editor.state.selection.node===node;
    const cleanup=()=>{
      document.removeEventListener('pointermove',mv);document.removeEventListener('pointerup',up);
      document.removeEventListener('pointercancel',pointerCancel);
      window.removeEventListener('blur',cancel);window.removeEventListener('keydown',escape,true);
      dragging=false;cancelDrag=undefined;tip.textContent='';
      el.style.setProperty('width',originalWidth,widthPriority);el.style.setProperty('height',originalHeight,heightPriority);
    };
    const cancel=()=>{cleanup();if(!editor.isDestroyed)place();};
    const pointerCancel=(e:PointerEvent)=>{if(e.pointerId===pointer)cancel();};
    const escape=(e:KeyboardEvent)=>{if(e.key==='Escape'){e.preventDefault();e.stopPropagation();cancel();}};
    const mv = (m: PointerEvent) => {
      if(m.pointerId!==pointer)return;
      if(!active()){cancel();return;}
      if(m.clientX===x0&&!moved)return;
      w = Math.max(24, Math.min(limit, w0 + sign * (m.clientX - x0) / scale));
      moved=true;
      el.style.width = w + 'px'; el.style.height = 'auto';
      const r = el.getBoundingClientRect();
      Object.assign(box.style, { left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px' });
      tip.textContent = Math.round((w / maxW()) * 100) + '%';
    };
    const up = (e:PointerEvent) => {
      if(e.pointerId!==pointer)return;
      const commit=active()&&moved&&Math.round(w)!==Math.round(w0);
      cleanup();
      if(commit)editor.chain().focus().updateAttributes('image', { width: Math.round(w), height: null }).run();
      if(!editor.isDestroyed)place();
    };
    cancelDrag=cancel;
    document.addEventListener('pointermove', mv); document.addEventListener('pointerup', up);
    document.addEventListener('pointercancel',pointerCancel);
    window.addEventListener('blur',cancel);window.addEventListener('keydown',escape,true);
  });
}
