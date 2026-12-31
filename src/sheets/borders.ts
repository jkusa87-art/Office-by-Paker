import type { Merge, Sheet, Style } from './model';

const labels = {
  t:'Górna krawędź', b:'Dolna krawędź', l:'Lewa krawędź', r:'Prawa krawędź',
  h:'Linie między wierszami', v:'Linie między kolumnami',
};
type Edge = keyof typeof labels;
type Changes = Partial<Record<Edge,boolean>>;
const sides = ['t','b','l','r'] as const;

export function cellBorder(changes:Changes, box:Merge, r:number, c:number, old='') {
  const edges:Edge[] = [r===box.r1?'t':'h', r===box.r2?'b':'h', c===box.c1?'l':'v', c===box.c2?'r':'v'];
  return sides.filter((side,i)=>changes[edges[i]] ?? (typeof old==='string'&&old.includes(side))).join('');
}

// Count each shared boundary once, even if the file draws it on both cells.
function existing(sh:Sheet, box:Merge) {
  const {r1,r2,c1,c2}=box;
  const rows=r2-r1+1, cols=c2-c1+1;
  const total={t:cols,b:cols,l:rows,r:rows,h:(rows-1)*cols,v:(cols-1)*rows};
  const count={t:0,b:0,l:0,r:0,h:0,v:0};
  const at=(r:number,c:number)=>{const bd=sh.cells[r+','+c]?.s?.bd;return typeof bd==='string'?bd:'';};
  function visit(r:number,c:number){
    const bd=at(r,c);
    if (!bd) return;
    if (bd.includes('t')) { if (r===r1) count.t++; else count.h++; }
    if (bd.includes('b')) { if (r===r2) count.b++; else if (!at(r+1,c).includes('t')) count.h++; }
    if (bd.includes('l')) { if (c===c1) count.l++; else count.v++; }
    if (bd.includes('r')) { if (c===c2) count.r++; else if (!at(r,c+1).includes('l')) count.v++; }
  }
  if (rows*cols<4096) {
    for(let r=r1;r<=r2;r++) for(let c=c1;c<=c2;c++) visit(r,c);
  } else {
    for(const key of Object.keys(sh.cells)){
      const [r,c]=key.split(',').map(Number);
      if(Number.isSafeInteger(r)&&Number.isSafeInteger(c)&&key===r+','+c&&r>=r1 && r<=r2 && c>=c1 && c<=c2) visit(r,c);
    }
  }
  return {total,count};
}

export function mountBorders(bg: HTMLElement, cur:Style, box:Merge, sh:Sheet) {
  const panel=bg.querySelector<HTMLElement>('#fc-bd')!;
  const color=bg.querySelector<HTMLSelectElement>('#fc-bc')!;
  const weight=bg.querySelector<HTMLSelectElement>('#fc-bw')!;
  const caption=bg.querySelector<HTMLElement>('#fc-caption')!;
  const {total,count}=existing(sh,box);
  const edges=(Object.keys(labels) as Edge[]).filter(e=>total[e]>0);
  const changes:Changes={};
  panel.innerHTML=`<div class="border-square" role="group" aria-label="Krawędzie zaznaczenia">
    ${edges.map(e=>`<button type="button" data-edge="${e}" aria-label="${labels[e]}" title="${labels[e]}"></button>`).join('')}
    </div><div class="border-actions">
    <span>Kliknij linię, aby ją dodać lub usunąć.</span>
    <button type="button" data-border="all">Wszystkie linie</button>
    ${edges.length>4?'<button type="button" data-border="outer">Tylko ramka</button>':''}
    <button type="button" data-border="none">Usuń wszystkie</button>
    </div>`;
  const buttons=panel.querySelectorAll<HTMLButtonElement>('[data-edge]');
  function state(e:Edge){
    return changes[e] ?? (count[e]===0 ? false : count[e]===total[e] ? true : 'mixed');
  }
  function refresh(){
    const bw=weight.value || cur.bw;
    panel.style.setProperty('--edge-color',color.value || (cur.bc && /^#[0-9a-f]{6}$/i.test(cur.bc)?cur.bc:'#111111'));
    panel.style.setProperty('--edge-width',bw==='thick'?'4px':bw==='medium'?'3px':'2px');
    buttons.forEach(b=>b.setAttribute('aria-pressed',String(state(b.dataset.edge as Edge))));
    caption.textContent=edges.some(e=>state(e)==='mixed')?'Różne obramowania':
      edges.every(e=>state(e))?'Wszystkie linie':edges.every(e=>!state(e))?'Brak obramowania':
      edges.every(e=>state(e)==='tblr'.includes(e))?'Tylko ramka':'Własne obramowanie';
  }
  buttons.forEach(b=>b.addEventListener('click',()=>{
    const e=b.dataset.edge as Edge;
    changes[e]=state(e)!==true;
    refresh();
  }));
  panel.querySelectorAll<HTMLButtonElement>('[data-border]').forEach(b=>b.addEventListener('click',()=>{
    for(const e of edges) changes[e]=b.dataset.border==='all' || (b.dataset.border==='outer' && 'tblr'.includes(e));
    refresh();
  }));
  color.addEventListener('change',refresh);
  weight.addEventListener('change',refresh);
  refresh();
  return ()=>Object.keys(changes).length ? changes : null;
}
