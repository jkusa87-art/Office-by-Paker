import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {mountFindBar,FindReplacementLimitError} from '../src/findbar';
import {mountSlides} from '../src/slides/slideapp';
import {closeCtxMenu} from '../src/ctxpopup';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
it('P07-047 inverse chi-square supports left and right probabilities without losing tiny right tails',async()=>{
 const wb=newWorkbook(),cases:[string,number|string][]=[
 ['CHISQ.INV(0.6,2)',-2*Math.log(0.4)],['CHISQ.INV.RT(1E-50,2)',-2*Math.log(1e-50)],
 ['CHIINV(0.1,2)',-2*Math.log(0.1)],['CHISQ.INV(0.93,1)',3.283020286],
 ['CHISQ.INV(0,2)',0],['CHISQ.INV.RT(1,2)',0],['CHISQ.INV.RT(0,2)','#LICZBA!'],
 ['CHISQ.INV(0.5,0)','#LICZBA!']];
 cases.forEach(([f],r)=>setCell(wb.sheets[0],r,0,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
 expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
 const v=e.value(0,r,0);if(typeof want==='number')expect(v,f).toBeCloseTo(want,7);else expect(String(v),f).toBe(want);
 });};check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P07-048 regex replacement refuses excessive context amplification atomically and reports the limit',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>'+'a'.repeat(5000)+'</p>'});
 const host=document.body.appendChild(document.createElement('main'));
 try{
 const ad=writerFindAdapter(ed),before=ed.getJSON();
 const opts={matchCase:true,whole:false,regex:true};
 expect(ad.search('a',opts)).toBe(5000);
 expect(()=>ad.replaceAll('$'+String.fromCharCode(96))).toThrow(FindReplacementLimitError);
 expect(ed.getJSON()).toEqual(before);
 expect(()=>ad.replaceCurrent('\n'.repeat(100001))).toThrow(FindReplacementLimitError);
 expect(()=>ad.replaceAll('\r\n'.repeat(21))).toThrow(FindReplacementLimitError);
 expect(ed.getJSON()).toEqual(before);
 // Real findbar routes the same bounded adapter error to its live status.
 const bar=mountFindBar(host,ad);bar.open(true);
 host.querySelector<HTMLButtonElement>('[data-a=regex]')!.click();
 const q=host.querySelector<HTMLInputElement>('.fb-q')!,rep=host.querySelector<HTMLInputElement>('.fb-r')!;
 q.value='a';q.dispatchEvent(new Event('input',{bubbles:true}));
 rep.value='$'+String.fromCharCode(96);host.querySelector<HTMLButtonElement>('[data-a=repall]')!.click();
 expect(host.querySelector('.fb-count')?.textContent).toContain('Zbyt duża zamiana');
 expect(ed.getJSON()).toEqual(before);
 // Ordinary replacements remain undoable.
 expect(ad.replaceAll('b')).toBe(5000);expect(ed.state.doc.textContent).toBe('b'.repeat(5000));
 expect(ed.commands.undo()).toBe(true);expect(ed.getJSON()).toEqual(before);
 }finally{ed.destroy();host.remove();}
},15000);
it('P07-049 stale slide and object menus cannot delete another slide or shape',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));
 try{
 await mountSlides(root,null);
 const layout=root.querySelector<HTMLSelectElement>('#layout')!;layout.value='content';layout.dispatchEvent(new Event('change'));
 const state=(window as any).__slides,deck=state.deck;
 const first=deck.slides[0],second=deck.slides[1];
 const thumb=(i:number)=>root.querySelector<HTMLElement>('.thumb[data-i="'+i+'"]')!;
 const right=(target:HTMLElement)=>target.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
 const button=(label:string)=>Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent?.trim()===label)!;
 right(thumb(0));const old=button('Usuń slajd');expect(old).toBeTruthy();thumb(1).click();old.click();
 expect(deck.slides).toEqual([first,second]);
 thumb(0).click();const shape=root.querySelector<HTMLElement>('#stage .sel-el:not(.mst)')!;
 right(shape);const oldObject=button('Usuń');expect(oldObject).toBeTruthy();thumb(1).click();
 const before=JSON.stringify(second.els);oldObject.click();expect(JSON.stringify(second.els)).toBe(before);
 right(thumb(1));button('Usuń slajd').click();expect(deck.slides).toHaveLength(1);
 root.querySelector<HTMLButtonElement>('#undo')!.click();expect(deck.slides).toHaveLength(2);
 }finally{closeCtxMenu();window.dispatchEvent(new Event('paker:leave'));root.remove();localStorage.clear();vi.unstubAllGlobals();}
});
