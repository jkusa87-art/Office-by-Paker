import { expect, it } from 'vitest';
import { htmlToParas, parasToHtml } from '../src/slides/slideapp';
import { newDeck } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';

it('keeps contenteditable manual line breaks through slide editing and both presentation formats',async()=>{
  const root=document.createElement('div'); document.body.appendChild(root);
  try {
    root.innerHTML='<p><span style="font-weight:700;font-size:24px">One<br>Two<br><br>Three</span></p><p><br></p>';
    const paras=htmlToParas(root);
    expect(paras.map(p=>p.runs.map(r=>r.t).join(''))).toEqual(['One\nTwo\n\nThree','']);
    expect(paras[0].runs.every(r=>r.b&&r.size===24)).toBe(true);
    root.innerHTML=parasToHtml(paras);
    expect(htmlToParas(root).map(p=>p.runs.map(r=>r.t).join(''))).toEqual(['One\nTwo\n\nThree','']);
    const deck=newDeck();
    deck.slides[0].els=[{id:'softlines',type:'text',x:10,y:10,w:100,h:100,paras}];
    for(const imported of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]) {
      const first=imported.slides[0].els[0].paras![0].runs;
      expect(first.map(r=>r.t).join('')).toBe('One\nTwo\n\nThree');
      expect(first.every(r=>r.b&&r.size===24)).toBe(true);
    }
  } finally {root.remove();}
});

