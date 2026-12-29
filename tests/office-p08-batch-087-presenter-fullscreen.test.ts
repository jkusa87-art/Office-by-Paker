import { afterEach,expect,it,vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { newDeck,blankSlide } from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function mount(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const deck=newDeck();
  deck.slides.push(blankSlide());
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  const root=document.body.appendChild(document.createElement('main')); await mountSlides(root,null);
  return root;
}

it('closes the show when its fullscreen ends and never exits an unrelated fullscreen',async()=>{
  const root=await mount();
  let fullscreen:Element|null=null;
  const property=Object.getOwnPropertyDescriptor(document,'fullscreenElement');
  const req=Object.getOwnPropertyDescriptor(HTMLElement.prototype,'requestFullscreen');
  const ext=Object.getOwnPropertyDescriptor(document,'exitFullscreen');
  const change=()=>document.dispatchEvent(new Event('fullscreenchange'));
  const request=vi.fn(function(this:HTMLElement){fullscreen=this;change();return Promise.resolve();});
  const exit=vi.fn(async()=>{fullscreen=null;change();});
  Object.defineProperty(document,'fullscreenElement',{configurable:true,get:()=>fullscreen});
  Object.defineProperty(HTMLElement.prototype,'requestFullscreen',{configurable:true,value:request});
  Object.defineProperty(document,'exitFullscreen',{configurable:true,value:exit});
  try {
    const trigger=root.querySelector<HTMLButtonElement>('#play')!;
    trigger.focus();trigger.click();
    expect(fullscreen).toBe(document.querySelector('.show'));
    fullscreen=null;change(); // e.g. Escape/back handled by the browser
    expect(document.querySelector('.show')).toBeNull();
    expect(document.activeElement).toBe(trigger);
    expect(exit).not.toHaveBeenCalled();

    fullscreen=root;
    trigger.click();
    expect(document.querySelector('.show')).not.toBeNull();
    expect(request).toHaveBeenCalledTimes(1);
    document.querySelector('.show')!.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
    expect(document.querySelector('.show')).toBeNull();
    expect(fullscreen).toBe(root);
    expect(exit).not.toHaveBeenCalled();
  } finally {
    const restore=(target:object,name:string,desc?:PropertyDescriptor)=>{if(desc)Object.defineProperty(target,name,desc);else Reflect.deleteProperty(target,name);};
    restore(document,'fullscreenElement',property);restore(HTMLElement.prototype,'requestFullscreen',req);restore(document,'exitFullscreen',ext);
  }
});
