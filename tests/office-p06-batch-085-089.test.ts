import {afterEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,type Deck,type El} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
async function open(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main')),d=newDeck();
 const object=(id:string,x:number,b?:boolean):El=>({id,type:'text',x,y:20,w:200,h:100,fill:'#ffffff',line:'#000000',lineW:id==='a'?3:1,paras:[{runs:[{t:id,b,size:18}]}]});
 d.slides[0].els=[object('a',20,true),object('b',260)];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
 await mountSlides(root,null);
 const deck=(window as any).__slides.deck as Deck;
 const key=(key:string,ctrlKey=false,altKey=false)=>{const e=new KeyboardEvent('keydown',{key,ctrlKey,altKey,bubbles:true,cancelable:true});document.dispatchEvent(e);return e;};
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 const input=(id:string,v:string,type='input')=>{const el=root.querySelector<HTMLInputElement>('#'+id)!;el.value=v;el.dispatchEvent(new Event(type,{bubbles:true}));};
 const els=()=>deck.slides[0].els;
 key('a',true);
 return {root,deck,key,click,input,els};
}
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('P06-085 selected text objects receive uniform formatting in one undoable operation',async()=>{
 const {deck,key,click,input,els}=await open();
 click('bold');expect(els().map(e=>!!e.paras?.[0].runs[0].b)).toEqual([true,true]);
 key('z',true);expect(els().map(e=>!!e.paras?.[0].runs[0].b)).toEqual([true,false]);
 key('y',true);expect(els().every(e=>e.paras?.[0].runs[0].b)).toBe(true);
 key('a',true);input('size','28','change');click('al-center');
 expect(els().every(e=>e.paras?.[0].runs[0].size===28&&e.paras[0].align==='center')).toBe(true);
 for(const [exp,imp] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
  const copy=await imp(await exp(deck));expect(copy.slides[0].els.every(e=>e.paras?.[0].runs[0].b&&e.paras[0].align==='center')).toBe(true);
 }
});
it('P06-086 selected objects receive fill together and undo restores both',async()=>{
 const {key,input,els}=await open();input('fill','#123456');
 expect(els().map(e=>e.fill)).toEqual(['#123456','#123456']);
 key('z',true);expect(els().map(e=>e.fill)).toEqual(['#ffffff','#ffffff']);
 key('y',true);expect(els().map(e=>e.fill)).toEqual(['#123456','#123456']);
});
it('P06-087 selected objects receive outline color together without changing widths',async()=>{
 const {key,input,els}=await open();input('line','#aa1122');
 expect(els().map(e=>[e.line,e.lineW])).toEqual([['#aa1122',3],['#aa1122',1]]);
 key('z',true);expect(els().map(e=>[e.line,e.lineW])).toEqual([['#000000',3],['#000000',1]]);
});
it('P06-088 AltGr shortcuts do not duplicate or delete slide objects',async()=>{
 const {key,els}=await open();
 expect(key('d',true,true).defaultPrevented).toBe(false);expect(els()).toHaveLength(2);
 expect(key('Delete',true,true).defaultPrevented).toBe(false);expect(els()).toHaveLength(2);
 key('d',true);expect(els()).toHaveLength(4);
});
it('P06-089 paste inside slide wizard does not mutate background slide',async()=>{
 const {root,els}=await open();root.querySelector<HTMLButtonElement>('#slwiz')!.click();
 const wizard=root.querySelector('.wiz')!;const target=wizard.querySelector('button')!;
 const paste=(node:EventTarget)=>node.dispatchEvent(Object.assign(new Event('paste',{bubbles:true,cancelable:true}),{clipboardData:{getData:(type:string)=>type==='text/plain'?'new text':'',files:[]}}));
 paste(target);expect(els()).toHaveLength(2);
 wizard.remove();paste(document);expect(els()).toHaveLength(3);
});
