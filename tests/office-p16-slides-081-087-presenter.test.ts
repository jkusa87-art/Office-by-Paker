import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide,newDeck,type Deck,type Slide } from '../src/slides/model';
import { mountSlides } from '../src/slides/slideapp';
const sample=():Deck=>({...newDeck(),slides:['Ukryty początek','Pierwszy','Ukryty środek','Ostatni','Ukryty koniec'].map((name,i):Slide=>({...blankSlide(),notes:'Notatki: '+name,hidden:i%2===0,els:[{id:'s'+i,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:name}]}]}]}))});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.useRealTimers();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function launch(deck=sample()){
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:1}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const play=()=>root.querySelector<HTMLButtonElement>('#presenter')!.click();
 const overlay=()=>document.querySelector<HTMLElement>('.show.presenter')!;
 const box=()=>overlay().querySelector<HTMLElement>('.showstage')!;
 const btn=(name:string)=>overlay().querySelector<HTMLButtonElement>('[data-show="'+name+'"]')!;
 const node=(name:string)=>overlay().querySelector<HTMLElement>(name)!;
 const key=(key:string,target:EventTarget=document,repeat=false)=>target.dispatchEvent(new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true,repeat}));
 return {root,play,overlay,box,btn,node,key};
}
describe('P16-081–087: presenter control and accessibility',()=>{
 it('P16-081 first and last controls navigate visible boundaries, disable inactive buttons and restore focus',async()=>{
   const a=await launch();a.play();expect(a.btn('slide-first').disabled).toBe(true);
   a.btn('slide-last').click();expect(a.box().textContent).toContain('Ostatni');expect(a.btn('slide-last').disabled).toBe(true);
   expect(document.activeElement).toBe(a.overlay());a.btn('slide-first').click();expect(a.box().textContent).toContain('Pierwszy');
 });
 it('P16-082 progress is based on actually presented slides and has a readable value',async()=>{
   const a=await launch();a.play();const p=a.node('[data-role=visible-progress]') as HTMLProgressElement;
   expect(p.max).toBe(2);expect(p.value).toBe(1);expect(a.node('[data-role=visible-progress-count]').textContent).toBe('1/2');
   a.btn('slide-last').click();expect(p.value).toBe(2);expect(p.getAttribute('aria-valuetext')).toBe('2 z 2 widocznych slajdów');
 });
 it('P16-083 enlarges presenter notes without changing the slide or capturing range arrow keys',async()=>{
   const a=await launch();a.play();const range=a.node('[data-show=notes-size]') as HTMLInputElement;
   range.value='32';range.dispatchEvent(new Event('input',{bubbles:true}));expect(a.node('.pv-notes').style.fontSize).toBe('32px');
   range.focus();a.key('ArrowRight',range);expect(a.box().textContent).toContain('Pierwszy');
   a.btn('slide-last').click();expect(a.node('.pv-notes').style.fontSize).toBe('32px');
 });
 it('P16-084 conceals and restores presenter notes without deleting them and removes hidden input from focus',async()=>{
   const a=await launch();a.play();a.btn('notes-toggle').click();expect(a.node('.pv-notes').hidden).toBe(true);
   expect((a.node('[data-show=notes-size]') as HTMLInputElement).disabled).toBe(true);
   a.btn('slide-last').click();a.btn('notes-toggle').click();expect(a.node('.pv-notes').hidden).toBe(false);expect(a.node('.pv-notes').textContent).toContain('Ostatni');
 });
 it('P16-085 starts presenter in a window from selected thumbnail with no fullscreen request',async()=>{
   const a=await launch();const descriptor=Object.getOwnPropertyDescriptor(HTMLElement.prototype,'requestFullscreen');const request=vi.fn(async()=>{});
   Object.defineProperty(HTMLElement.prototype,'requestFullscreen',{configurable:true,value:request});
   try{
     a.root.querySelector<HTMLElement>('.thumb[data-i="3"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
     const item=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes('Widok prowadzącego w oknie od tego slajdu'))!;
     expect(item).toBeTruthy();item.click();expect(a.box().textContent).toContain('Ostatni');expect(request).not.toHaveBeenCalled();a.key('Escape');
   }finally{if(descriptor)Object.defineProperty(HTMLElement.prototype,'requestFullscreen',descriptor);else Reflect.deleteProperty(HTMLElement.prototype,'requestFullscreen');}
 });
 it('P16-086 pauses and resumes auto timing with one keyboard press and ignores repeated or input keys',async()=>{
   const d=sample();d.slides[1].advanceAfter=1;const a=await launch(d);vi.useFakeTimers();a.play();vi.advanceTimersByTime(300);
   a.key('p');expect(a.btn('auto-pause').getAttribute('aria-pressed')).toBe('true');
   a.key('p',document,true);a.key('p',a.node('[data-show=slide-number]'));vi.advanceTimersByTime(2000);expect(a.box().textContent).toContain('Pierwszy');
   a.key('p');vi.advanceTimersByTime(700);expect(a.box().textContent).toContain('Ostatni');
 });
 it('P16-087 keyboard pauses, resets and starts presenter clock independently of slide timing',async()=>{
   const a=await launch();vi.useFakeTimers();a.play();vi.advanceTimersByTime(2000);expect(a.node('.pv-timer').textContent).toBe('00:02');
   a.key('t');vi.advanceTimersByTime(2000);expect(a.node('.pv-timer').textContent).toBe('00:02');
   a.key('r');expect(a.node('.pv-timer').textContent).toBe('00:00');a.key('t');vi.advanceTimersByTime(1000);expect(a.node('.pv-timer').textContent).toBe('00:01');
 });
});
