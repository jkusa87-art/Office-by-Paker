import {afterEach,expect,it,vi} from 'vitest';
import {MATHML,mathmlToLinear,mathmlDocument} from '../src/io/mathml';
import {newDeck,type El} from '../src/slides/model';
import {findSlideMatches,replaceSlideMatches} from '../src/slides/search';
import {mountSlides} from '../src/slides/slideapp';

it('P18-010: a semicolon in a foreign MathML root degree stays inside the degree',()=>{
 const math=new DOMParser().parseFromString('<math xmlns="'+MATHML+'"><mroot><mi>x</mi><mrow><mi>a</mi><mo>;</mo><mi>b</mi></mrow></mroot></math>','application/xml').documentElement;
 const linear=mathmlToLinear(math);
 expect(linear).toBe('root((a ; b);x)');
 const output=new DOMParser().parseFromString(mathmlDocument(linear!),'application/xml');
 const root=output.getElementsByTagNameNS(MATHML,'mroot')[0];
 expect(root.children[0].textContent).toBe('x');
 expect(root.children[1].textContent).toContain('a;b');
});
const sample=()=>{const d=newDeck();const el:El={id:'space',type:'text',x:10,y:15,w:160,h:70,paras:[{runs:[{t:'Plan  A PlanB'}]}]};d.slides[0].els=[el];return d;};
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem('obp.slides.draft.v1');vi.unstubAllGlobals();});
it('P18-019: literal search and replace preserves requested spaces, including spaces alone',()=>{
 const d=sample();const exact=findSlideMatches(d,'Plan ','text').hits;
 expect(exact).toHaveLength(1);expect(exact[0].length).toBe(5);
 const spaces=findSlideMatches(d,'  ','text').hits;expect(spaces).toHaveLength(1);
 expect(replaceSlideMatches(d,spaces,' ')).toBe(1);
 expect(d.slides[0].els[0].paras![0].runs.map(r=>r.t).join('')).toBe('Plan A PlanB');
});
it('P18-019: dialog can remove double spaces without matching PlanB or removing any letters',async()=>{
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:sample(),cur:0}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 document.dispatchEvent(new KeyboardEvent('keydown',{key:'h',ctrlKey:true,bubbles:true,cancelable:true}));
 const submit=async(values:string[])=>{
  const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
  values.forEach((v,i)=>{(f.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v;});
  f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  await Promise.resolve();await Promise.resolve();await Promise.resolve();
 };
 await submit(['  ','Tekst obiektów','Nie rozróżniaj','Dowolny fragment',' ','Zamień wszystkie wystąpienia','Wszystkie slajdy']);
 await submit([]);
 const live=((window as any).__slides).deck;
 expect(live.slides[0].els[0].paras[0].runs.map((r:{t:string})=>r.t).join('')).toBe('Plan A PlanB');
});
