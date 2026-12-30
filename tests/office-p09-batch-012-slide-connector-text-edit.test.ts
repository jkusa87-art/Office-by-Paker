import { afterEach,expect,it,vi } from 'vitest';
import { mountSlides } from '../src/slides/slideapp';
import { newDeck,type Deck,type El } from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function mount(els:El[]){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const deck=newDeck();
  deck.slides[0].els=els;
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  const root=document.body.appendChild(document.createElement('main')); await mountSlides(root,null);
  const current=()=>(window as unknown as {__slides:{deck:Deck}}).__slides.deck.slides[0].els;
  return {root,current};
}

it('does not open a misleading text editor for connector text that is not displayed or exported',async()=>{
  const {root,current}=await mount([{id:'a',type:'arrow',x:10,y:15,w:100,h:0,line:'#112233',lineW:2}]);
  const arrow=root.querySelector('#stage [data-id="a"]')!;
  arrow.dispatchEvent(new MouseEvent('pointerdown',{bubbles:true,cancelable:true}));
  window.dispatchEvent(new MouseEvent('pointerup'));
  document.body.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
  expect(root.querySelector('#stage .txt.editing')).toBeNull();
  expect(root.querySelector('.toast')?.textContent).toContain('pole tekstowe');
  expect(current()[0].paras).toBeUndefined();
  arrow.dispatchEvent(new MouseEvent('dblclick',{bubbles:true,cancelable:true}));
  expect(root.querySelector('#stage .txt.editing')).toBeNull();
  expect(current()[0].paras).toBeUndefined();
});
