import {it,expect,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
function key(el:HTMLElement,value:string){
 const event=new KeyboardEvent('keydown',{key:value,bubbles:true,cancelable:true});
 el.dispatchEvent(event);return event;
}
function setup(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 return document.body.appendChild(document.createElement('main'));
}
function cleanup(root:HTMLElement){window.dispatchEvent(new Event('paker:leave'));root.remove();localStorage.clear();vi.unstubAllGlobals();}
it('P07-069: slide thumbnails expose current slide and can be activated by keyboard with focus retained',async()=>{
 const root=setup();
 try{
 await mountSlides(root,null);
 const layout=root.querySelector<HTMLSelectElement>('#layout')!;layout.value='content';layout.dispatchEvent(new Event('change'));
 const thumb=(i:number)=>root.querySelector<HTMLElement>('.thumb[data-i="'+i+'"]')!;
 expect(thumb(0).getAttribute('role')).toBe('button');expect(thumb(0).tabIndex).toBe(0);
 expect(thumb(0).getAttribute('aria-label')).toBeTruthy();
 const first=thumb(0);first.focus();expect(key(first,'Enter').defaultPrevented).toBe(true);
 expect(thumb(0).getAttribute('aria-current')).toBe('true');expect(document.activeElement).toBe(thumb(0));
 const second=thumb(1);second.focus();expect(key(second,' ').defaultPrevented).toBe(true);
 expect(thumb(1).getAttribute('aria-current')).toBe('true');expect(thumb(0).hasAttribute('aria-current')).toBe(false);
 expect(document.activeElement).toBe(thumb(1));
 first.click();expect(thumb(1).getAttribute('aria-current')).toBe('true');
 }finally{cleanup(root);}
});
it('P07-070: section rename is keyboard accessible and cancellation preserves focus and name',async()=>{
 const root=setup();
 try{
 await mountSlides(root,null);
 const deck=(window as any).__slides.deck;
 deck.slides[0].section={id:'keyboard-section',name:'Original'};
 root.querySelector<HTMLButtonElement>('#master')!.click();root.querySelector<HTMLButtonElement>('#master-close')!.click();
 const label=root.querySelector<HTMLElement>('.sec-head span[role="button"]')!;
 expect(label).toBeTruthy();expect(label.tabIndex).toBe(0);expect(label.getAttribute('aria-label')).toContain('Original');
 label.focus();expect(key(label,'Enter').defaultPrevented).toBe(true);
 const form=root.querySelector<HTMLFormElement>('.modal[role="dialog"]')!;
 expect(form).toBeTruthy();expect(form.querySelector<HTMLInputElement>('input')!.value).toBe('Original');
 key(form,'Escape');await Promise.resolve();
 expect(root.querySelector('.modal')).toBeNull();expect(document.activeElement).toBe(label);
 expect(deck.slides[0].section.name).toBe('Original');
 key(label,' ');const next=root.querySelector<HTMLFormElement>('.modal')!;
 next.querySelector<HTMLInputElement>('input')!.value='New name';
 next.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();
 expect(deck.slides[0].section.name).toBe('New name');
 }finally{cleanup(root);}
});
