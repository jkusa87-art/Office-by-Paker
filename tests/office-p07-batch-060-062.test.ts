import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string][],setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
 const wb=newWorkbook();setup?.(wb);cases.forEach(([f],r)=>setCell(wb.sheets[0],r,4,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',4']?.f).toBe(f);
  const v=e.value(0,r,4);if(typeof want==='number'){
   if(want===0)expect(v,f).toBe(0);
   else {expect(typeof v,f).toBe('number');expect((v as number)/want,f).toBeCloseTo(1,8);}
  }else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
import {vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
it('P07-060 confidence interval with Student t distribution, validation and XLSX/ODS',async()=>{
 await verify([['CONFIDENCE.T(0.5,1,2)',1/Math.sqrt(2)],['CONFIDENCE.T(0.5,1,2.9)',1/Math.sqrt(2)],
 ['CONFIDENCE.T(0.05,1,50)',0.28419685549573064],['CONFIDENCE.T(0.5,1,1)','#DZIEL/0!'],
 ['CONFIDENCE.T(0,1,2)','#LICZBA!'],['CONFIDENCE.T(0.5,0,2)','#LICZBA!']]);
});
it('P07-061 presenter notes and transition controls cannot change master or slides when in master mode',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));
 try{
 await mountSlides(root,null);
 const deck=(window as any).__slides.deck;
 const notes=root.querySelector<HTMLTextAreaElement>('#notes')!,trans=root.querySelector<HTMLSelectElement>('#trans')!;
 notes.value='Original';notes.dispatchEvent(new Event('input',{bubbles:true}));notes.dispatchEvent(new Event('blur'));
 trans.value='fade';trans.dispatchEvent(new Event('change'));
 root.querySelector<HTMLButtonElement>('#master')!.click();
 expect(notes.disabled).toBe(true);
 const before=JSON.stringify(deck);
 notes.value='stale';notes.dispatchEvent(new Event('input',{bubbles:true}));
 trans.value='push';trans.dispatchEvent(new Event('change'));
 root.querySelector('#trans-all')!.dispatchEvent(new MouseEvent('click',{bubbles:true}));
 expect(JSON.stringify(deck)).toBe(before);
 root.querySelector<HTMLButtonElement>('#master-close')!.click();
 expect(notes.disabled).toBe(false);expect(notes.value).toBe('Original');expect(trans.value).toBe('fade');
 }finally{window.dispatchEvent(new Event('paker:leave'));root.remove();localStorage.clear();vi.unstubAllGlobals();}
});
it('P07-062 section disclosure exposes its expanded state and labels to assistive technology',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));
 try{
 await mountSlides(root,null);
 const state=(window as any).__slides;
 state.deck.slides[0].section={id:'sec-test',name:'Test'};
 // Re-render by entering and leaving the master.
 root.querySelector<HTMLButtonElement>('#master')!.click();
 root.querySelector<HTMLButtonElement>('#master-close')!.click();
 const fold=()=>root.querySelector<HTMLButtonElement>('.sec-head [data-a="fold"]')!;
 expect(fold().getAttribute('aria-expanded')).toBe('true');
 for(const el of root.querySelectorAll('.sec-head button'))expect(el.getAttribute('aria-label')).toBeTruthy();
 fold().focus();fold().click();expect(fold().getAttribute('aria-expanded')).toBe('false');
 expect(document.activeElement).toBe(fold());
 expect(root.querySelector('.thumb[data-i="0"]')).toBeNull();
 fold().click();expect(fold().getAttribute('aria-expanded')).toBe('true');
 expect(document.activeElement).toBe(fold());
 expect(root.querySelector('.thumb[data-i="0"]')).toBeTruthy();
 }finally{window.dispatchEvent(new Event('paker:leave'));root.remove();localStorage.clear();vi.unstubAllGlobals();}
});
