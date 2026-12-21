import type { Merge, Style } from './model';

const presets = [
  ['none','Brak obramowania',''],
  ['left','Lewa krawędź','l'], ['right','Prawa krawędź','r'], ['lr','Lewa i prawa','lr'],
  ['top','Górna krawędź','t'], ['bottom','Dolna krawędź','b'], ['tb','Góra i dół','tb'],
  ['outer','Tylko zewnętrzne','tblr'], ['rows','Ramka i wiersze','tblrh'],
  ['cols','Ramka i kolumny','tblrv'], ['inner','Tylko wewnętrzne','hv'],
  ['all','Wszystkie krawędzie','tblrhv'],
];
const lines: Record<string,string> = {
  t:'M3 3H27', b:'M3 27H27', l:'M3 3V27', r:'M27 3V27', h:'M3 15H27', v:'M15 3V27',
};
function pattern(edges:string) {
  return Array.from(edges, e=>lines[e] ?? '').join(' ');
}
export function cellBorder(mode:string, box:Merge, r:number, c:number, old='') {
  if (!mode) return old;
  const mask=presets.find(p=>p[0]===mode)?.[2] ?? '';
  const outside=[r===box.r1,r===box.r2,c===box.c1,c===box.c2];
  return Array.from('tblr').filter((side,i)=>mask.includes(outside[i]?side:i<2?'h':'v')).join('');
}

export function mountBorders(bg: HTMLElement, cur:Style, box:Merge) {
  const panel=bg.querySelector<HTMLElement>('#fc-bd')!;
  const color=bg.querySelector<HTMLSelectElement>('#fc-bc')!;
  const weight=bg.querySelector<HTMLSelectElement>('#fc-bw')!;
  const shape=(edges:string)=>`<svg viewBox="0 0 30 30" aria-hidden="true" fill="none">
    <path d="${pattern('tblrhv')}" stroke="#94a3b8" stroke-width="1" stroke-dasharray="2 2"/>
    <path d="${pattern(edges)}" stroke="currentColor" stroke-width="2" stroke-linecap="square"/></svg>`;
  panel.innerHTML=`<div class="border-options" role="group" aria-label="Obramowanie">${presets.map(([id,label,edges])=>
    `<button type="button" data-border="${id}" title="${label}" aria-label="${label}" aria-pressed="false">${shape(edges)}</button>`).join('')}</div>
    <div class="border-preview">${shape('')}</div>`;
  const buttons=panel.querySelectorAll<HTMLButtonElement>('button');
  const preview=panel.querySelector<SVGPathElement>('.border-preview path:last-child')!;
  const caption=bg.querySelector<HTMLElement>('#fc-caption')!;
  let mode='';
  function refresh(){
    const preset=presets.find(p=>p[0]===mode);
    const edges=preset?.[2] ?? cur.bd ?? '';
    const bw=weight.value || cur.bw;
    caption.textContent=preset?.[1] ?? 'Bez zmian';
    preview.setAttribute('d',pattern(edges.replace(box.r1===box.r2?'h':'','').replace(box.c1===box.c2?'v':'','')));
    preview.setAttribute('stroke',color.value || (cur.bc && /^#[0-9a-f]{6}$/i.test(cur.bc)?cur.bc:'#111111'));
    preview.setAttribute('stroke-width',bw==='thick'?'3':bw==='medium'?'2':'1');
    buttons.forEach(b=>b.setAttribute('aria-pressed',String(b.dataset.border===mode)));
  }
  buttons.forEach(b=>b.addEventListener('click',()=>{mode=mode===b.dataset.border?'':b.dataset.border!;refresh();}));
  color.addEventListener('change',refresh);
  weight.addEventListener('change',refresh);
  refresh();
  return ()=>mode;
}
