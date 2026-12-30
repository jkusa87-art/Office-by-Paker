import { paperScale } from './pagination';
// Uchwyty zmiany rozmiaru zaznaczonego obrazu (przeciąganie rogów, proporcje zostają).
import type { Editor } from '@tiptap/core';
import { NodeSelection } from '@tiptap/pm/state';
import { closeHistory } from '@tiptap/pm/history';

export function mountImageResize(editor: Editor, maxW: () => number) {
  const box = document.createElement('div');
  box.className = 'imgbox'; box.hidden = true;
  box.innerHTML = ['nw', 'ne', 'sw', 'se'].map((d) => `<i class="imgh" data-d="${d}"></i>`).join('') + '<span class="imgtip"></span>';
  document.body.appendChild(box);
  const tip = box.querySelector<HTMLElement>('.imgtip')!;
  let dragging = false;
  let cancelDrag: (()=>void) | undefined;

  const imgEl = (): HTMLImageElement | null => {
    if (editor.isDestroyed || !editor.isEditable) return null; // po wyjściu z dokumentu
    const s = editor.state.selection;
    if (!(s instanceof NodeSelection) || s.node.type.name !== 'image') return null;
    const dom = editor.view.nodeDOM(s.from);
    return dom instanceof HTMLImageElement ? dom : dom instanceof HTMLElement ? dom.querySelector('img') : null;
  };
  const place = () => {
    const el = imgEl();
    if (!el || !el.isConnected) { box.hidden = true; return; }
    const r = el.getBoundingClientRect();
    if (r.width < 2 || r.height < 2 || r.bottom <= 0 || r.top >= innerHeight || r.right <= 0 || r.left >= innerWidth) { box.hidden = true; return; }
    box.hidden = false;
    Object.assign(box.style, { left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px' });
  };
  const sync = () => { if (!dragging) place(); };
  const transaction = () => { if (dragging) cancelDrag?.(); else place(); };
  const geometryChanged=()=>{if(dragging)cancelDrag?.();else place();};
  editor.on('selectionUpdate', sync); editor.on('transaction', transaction);
  // setEditable emits an update even without a document transaction.
  editor.on('update', () => { if (!editor.isEditable && dragging) cancelDrag?.(); else sync(); });
  const sheet = editor.view.dom.closest('#sheet');
  sheet?.addEventListener('paperzoom', geometryChanged);
  editor.on('destroy', () => {
    cancelDrag?.();
    window.removeEventListener('scroll', sync, true);
    window.removeEventListener('resize', geometryChanged);
    sheet?.removeEventListener('paperzoom', geometryChanged);
    box.remove();
  });
  window.addEventListener('scroll', sync, true); window.addEventListener('resize', geometryChanged);
  place();

  box.addEventListener('pointerdown', (ev) => {
    const h = (ev.target as HTMLElement).closest<HTMLElement>('.imgh'); const el = imgEl();
    if (!h || !el || !editor.isEditable || ev.button !== 0 || dragging) return;
    ev.preventDefault(); ev.stopPropagation();
    const selection=editor.state.selection as NodeSelection;
    const pos=selection.from, node=selection.node, pointer=ev.pointerId;
    const scale = paperScale(el), r0 = el.getBoundingClientRect(), area=maxW();
    if(!Number.isFinite(scale)||scale<=0||!Number.isFinite(area)||area<=0||!Number.isFinite(r0.width)||!Number.isFinite(r0.height)||r0.width<=0||r0.height<=0)return;
    dragging = true;
    const x0=ev.clientX,y0=ev.clientY,w0=r0.width/scale,sign=h.dataset.d!.endsWith('e')?1:-1,signY=h.dataset.d!.startsWith('s')?1:-1;
    const limit = Math.max(40, area * 2);
    // Imported images may have been intentionally stretched. Only clear the
    // explicit height if the displayed ratio agrees with the natural ratio.
    const preserveHeight = Number(node.attrs.height) > 0 && el.naturalWidth > 0 && el.naturalHeight > 0 &&
      Math.abs(r0.width / r0.height - el.naturalWidth / el.naturalHeight) > 0.001;
    const resizeHeight = (width: number) => Math.max(1, Math.round(width * r0.height / r0.width));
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
      if(m.clientX===x0&&m.clientY===y0&&!moved)return;
      const dx=sign*(m.clientX-x0)/scale,dy=signY*(m.clientY-y0)/scale*r0.width/r0.height;
      const delta=Math.abs(dx)>=Math.abs(dy)?dx:dy;
      if(!Number.isFinite(delta)){cancel();return;}
      // Imported images can already lie outside the current interactive bounds.
      // Permit a move toward the range, never a reversal or a snap on return to origin.
      w = Math.max(Math.min(24,w0), Math.min(Math.max(limit,w0), w0 + delta));
      moved=true;
      el.style.width = w + 'px'; el.style.height = preserveHeight ? resizeHeight(w) + 'px' : 'auto';
      const r = el.getBoundingClientRect();
      Object.assign(box.style, { left: r.left + 'px', top: r.top + 'px', width: r.width + 'px', height: r.height + 'px' });
      tip.textContent = Math.round((w / area) * 100) + '%';
    };
    const up = (e:PointerEvent) => {
      if(e.pointerId!==pointer)return;
      const commit=active()&&moved&&Math.round(w)!==Math.round(w0);
      cleanup();
      if(commit){
        const tr=editor.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, width: Math.round(w), height: preserveHeight ? resizeHeight(Math.round(w)) : null });
        // setNodeMarkup replaces the leaf and its mapped selection may become a text cursor.
        tr.setSelection(NodeSelection.create(tr.doc,pos));
        editor.view.dispatch(closeHistory(tr));
      }
      if(!editor.isDestroyed)place();
    };
    cancelDrag=cancel;
    document.addEventListener('pointermove', mv); document.addEventListener('pointerup', up);
    document.addEventListener('pointercancel',pointerCancel);
    window.addEventListener('blur',cancel);window.addEventListener('keydown',escape,true);
  });
}
