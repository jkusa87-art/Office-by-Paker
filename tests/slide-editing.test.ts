import {afterEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {importPptx} from '../src/slides/pptx';
import {type Deck} from '../src/slides/model';
import * as ui from '../src/ui';

const leave=()=>window.dispatchEvent(new Event('paker:leave'));
afterEach(()=>{
  leave(); document.body.replaceChildren(); localStorage.clear();
  vi.restoreAllMocks();vi.unstubAllGlobals();
});
async function setup(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const saveDocument=vi.fn().mockResolvedValue(true);
  vi.stubGlobal('paker',{saveDocument});
  const root=document.body.appendChild(document.createElement('main'));
  await mountSlides(root,null);
  const notes=root.querySelector<HTMLTextAreaElement>('#notes')!;
  const edit=(s:string)=>{notes.focus();notes.value=s;notes.dispatchEvent(new Event('input',{bubbles:true}));};
  const key=(target:EventTarget,key:string,options:KeyboardEventInit={})=>{
    const e=new KeyboardEvent('keydown',{key,cancelable:true,bubbles:true,...options});
    target.dispatchEvent(e);return e;
  };
  const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
  const deck=(window as any).__slides.deck as Deck;
  return {notes,saveDocument,edit,key,click,deck,root};
}

it.each([false,true])('saves current notes without moving focus, save as=%s',async shiftKey=>{
  const {edit,key,notes,saveDocument}=await setup();
  edit('Pierwsza\nDruga');
  expect(key(notes,'s',{ctrlKey:true,shiftKey}).defaultPrevented).toBe(true);
  await vi.waitFor(()=>expect(saveDocument).toHaveBeenCalledOnce());
  const call=saveDocument.mock.calls[0];
  expect(call[3]).toBe(!shiftKey);
  expect((await importPptx(call[1])).slides[0].notes).toBe('Pierwsza\nDruga');
  expect(document.activeElement).toBe(notes);
});
it('undo and redo operate on notes before the textarea blurs',async()=>{
  const {edit,notes,click}=await setup();
  edit('Pierwsza');
  click('undo');expect(notes.value).toBe('');
  click('redo');expect(notes.value).toBe('Pierwsza');
  edit('Druga');click('undo');expect(notes.value).toBe('Pierwsza');
});
it('keeps note edits separate from a slide inserted by the toolbar',async()=>{
  const {edit,notes,click,root,deck}=await setup();
  edit('Tekst');
  const layout=root.querySelector<HTMLSelectElement>('#layout')!;
  layout.value='content';layout.dispatchEvent(new Event('change'));
  notes.blur();
  click('undo');
  expect(deck.slides).toHaveLength(1);
  expect(notes.value).toBe('Tekst');
  click('undo');expect(notes.value).toBe('');
});
it('recovers the current notes from an unblurred draft',async()=>{
  const {edit,root}=await setup();
  edit('Ważne\n\nPytania');
  window.dispatchEvent(new Event('pagehide'));
  leave();root.remove();
  expect((await setup()).notes.value).toBe('Ważne\n\nPytania');
});
function paste(target:EventTarget){
  const e=Object.assign(new Event('paste',{cancelable:true,bubbles:true}),{
    clipboardData:{files:[new File(['test'],'test.png',{type:'image/png'})]}
  });
  target.dispatchEvent(e);return e;
}
it('does not hijack clipboard images when pasting in speaker notes',async()=>{
  const {notes}=await setup();
  notes.focus();
  expect(paste(notes).defaultPrevented).toBe(false);
});
it('detaches paste handling when leaving a mounted presentation',async()=>{
  await setup();leave();
  expect(paste(document).defaultPrevented).toBe(false);
});
async function pendingImage(){
  const state=await setup();
  vi.spyOn(ui,'readAsDataUrl').mockResolvedValue('data:image/png;base64,AAAA');
  let image!:MockImage;
  class MockImage {
    naturalWidth=800;naturalHeight=400;
    onload!:()=>void;onerror!:()=>void;
    constructor(){image=this;}
  }
  vi.stubGlobal('Image',MockImage);
  paste(document);
  await vi.waitFor(()=>expect(image).toBeDefined());
  return {...state,image};
}
it('rejects broken images instead of inserting unusable objects',async()=>{
  const {image,deck}=await pendingImage();
  image.onerror();
  await new Promise(r=>setTimeout(r,0));
  expect(Object.keys(deck.media)).toHaveLength(0);
});
it('does not insert an image into a different slide after a delayed decode',async()=>{
  const {image,deck,key}=await pendingImage();
  key(document,'m',{ctrlKey:true});
  image.onload();
  await new Promise(r=>setTimeout(r,0));
  expect(deck.slides[1].els.some(el=>el.type==='image')).toBe(false);
});
it('keeps thin images visible at slide scale',async()=>{
  const {image,deck}=await pendingImage();
  image.naturalWidth=4000;image.naturalHeight=1;
  image.onload();
  await new Promise(r=>setTimeout(r,0));
  expect(deck.slides[0].els.find(el=>el.type==='image')?.h).toBeGreaterThanOrEqual(1);
});
it('commits slide text before editing speaker notes so undo keeps the text',async()=>{
  const {root,edit,click,deck}=await setup();
  root.querySelector<HTMLElement>('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
  const text=root.querySelector<HTMLElement>('#stage .txt.editing')!;
  text.innerHTML='<p>Nowy nagłówek</p>';
  text.dispatchEvent(new Event('input',{bubbles:true}));
  edit('Komentarz');
  click('undo');
  expect(deck.slides[0].notes).toBeUndefined();
  expect(deck.slides[0].els[0].paras?.[0].runs[0].t).toBe('Nowy nagłówek');
});
it('does not process a late paste after leaving during image decode',async()=>{
  const {image,deck}=await pendingImage();
  leave(); image.onload();
  await new Promise(r=>setTimeout(r,0));
  expect(Object.keys(deck.media)).toHaveLength(0);
});
it('keyboard auto-repeat does not open additional save dialogs',async()=>{
  const {key,notes,saveDocument}=await setup();
  key(notes,'s',{metaKey:true});
  key(notes,'s',{metaKey:true,repeat:true});
  await vi.waitFor(()=>expect(saveDocument).toHaveBeenCalledOnce());
});
