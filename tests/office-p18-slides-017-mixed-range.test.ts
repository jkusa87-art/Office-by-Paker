import {afterEach,expect,it,vi} from 'vitest';
import {blankSlide,newDeck,tableCellStyle,type Deck,type El} from '../src/slides/model';
import {mountSlides} from '../src/slides/slideapp';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
it('P18-017 edits only selected style properties in a mixed range through the actual dialog, with undo',async()=>{
  const table:El={id:'target-table',type:'table',x:10,y:15,w:240,h:120,cells:[['Head1','Head2'],['Cell A','Cell B'],['Third','Row']],hdr:true,fill:'#336699',fs:18,cellStyles:{'1:0':{fill:'#f7c064',font:'Liberation Sans',b:true,align:'right',size:27.5},'1:1':{color:'#003399',i:true,align:'center',size:21}}};
  const deck:Deck={...newDeck(),slides:[{...blankSlide(),els:[table]}]};
  const root=document.body.appendChild(document.createElement('main'));localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));await mountSlides(root,null);
  root.querySelector<HTMLElement>('#stage .sel-el[data-id="target-table"] td[data-r="1"][data-c="0"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
  const button=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes('Formatuj zakres komórek'));expect(button).toBeTruthy();button!.click();
  let form=root.querySelector<HTMLFormElement>('form.modal')!;expect(form).toBeTruthy();
  ['2','1','2','2'].forEach((v,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement).value=v);
  form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  await vi.waitFor(()=>expect(root.querySelector<HTMLFormElement>('form.modal')?.elements.namedItem('f9')).toBeTruthy());
  form=root.querySelector<HTMLFormElement>('form.modal')!;
  expect(Array.from({length:10},(_,i)=>(form.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value)).toEqual(Array(10).fill('Bez zmian'));
  (form.elements.namedItem('f2') as HTMLInputElement).value='32';
  form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  const live=()=>((window as any).__slides.deck as Deck).slides[0].els[0];
  await vi.waitFor(()=>expect(tableCellStyle(live(),1,1).size).toBe(32));
  for(const c of [0,1])expect(tableCellStyle(live(),1,c)).toEqual({...tableCellStyle(table,1,c),size:32});
  expect(tableCellStyle(live(),0,0)).toEqual(tableCellStyle(table,0,0));
  expect(tableCellStyle(live(),2,1)).toEqual(tableCellStyle(table,2,1));
  root.querySelector<HTMLButtonElement>('#undo')!.click();
  for(const c of [0,1])expect(tableCellStyle(live(),1,c)).toEqual(tableCellStyle(table,1,c));
});
