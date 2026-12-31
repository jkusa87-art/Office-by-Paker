import {afterEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {blankSlide,newDeck,type El} from '../src/slides/model';
import {findSlideMatches,replaceSlideMatches} from '../src/slides/search';
import {ensureChartPreviews} from '../src/slides/chartPreview';
const obj=(id:string):El=>({id,type:'text',x:10,y:15,w:160,h:70,paras:[{runs:[{t:'Plan'}]}],name:'Plan obiekt',alt:'Plan opis'});
function deck(){
 const d=newDeck();
 d.slides=[{...blankSlide(),els:[obj('one')]},{...blankSlide(),hidden:true,els:[obj('two')]}];
 d.master={...blankSlide(),els:[obj('master')]};
 return d;
}
it('P17-035 restricts find and replacement to the selected physical slide or actual master',()=>{
 const d=deck(),hit=findSlideMatches(d,'Plan','text',false,200,false,true,{slide:d.slides[1]}).hits;
 expect(hit.map(h=>h.element?.id)).toEqual(['two']);
 expect(replaceSlideMatches(d,hit,'Nowy')).toBe(1);
 expect(d.slides[0].els[0].paras![0].runs[0].t).toBe('Plan');
 expect(d.slides[1].els[0].paras![0].runs[0].t).toBe('Nowy');
 expect(findSlideMatches(d,'Plan','text',false,200,false,false,{slide:d.master}).hits.map(h=>h.element?.id)).toEqual(['master']);
 expect(findSlideMatches(d,'Plan','all',false,200,false,false,{slide:blankSlide()}).hits).toEqual([]);
});
it('P17-036 visible-only search and replacement never touches hidden slides or the master',()=>{
 const d=deck(),hits=findSlideMatches(d,'Plan','all',false,200,false,true,{visibleOnly:true}).hits;
 expect(hits.map(h=>h.element?.id)).toEqual(['one']);
 expect(replaceSlideMatches(d,hits,'Nowy')).toBe(1);
 expect(d.slides[1].els[0].paras![0].runs[0].t).toBe('Plan');
 expect(d.master!.els[0].paras![0].runs[0].t).toBe('Plan');
});
it('P17-037 explicit metadata replacement preserves content and validates names atomically',()=>{
 const d=deck(),hits=findSlideMatches(d,'Plan','metadata',false,200,false,true,{editableLabels:true}).hits;
 expect(hits).toHaveLength(4);
 const before=JSON.stringify(d);
 expect(replaceSlideMatches(d,hits,'Nowy')).toBeNull();
 expect(replaceSlideMatches(d,hits,'Nowy\nX',true)).toBeNull();
 expect(JSON.stringify(d)).toBe(before);
 expect(replaceSlideMatches(d,hits,'Nowy',true)).toBe(4);
 expect(d.slides[0].els[0]).toMatchObject({name:'Nowy obiekt',alt:'Nowy opis'});
 expect(d.slides[0].els[0].paras![0].runs[0].t).toBe('Plan');
});
it('P17-038 chart label replacement keeps numbers, missing masks and geometry; invalidates stale preview',async()=>{
 const d=deck();const c:El={id:'chart',type:'chart',x:10,y:10,w:300,h:200,img:'old',ch:{type:'column',title:'Plan tytuł',cats:['Plan A','Plan B'],series:[{name:'Plan seria',vals:[1,0],missing:[false,true]}]}};
 d.slides[0].els.push(c);d.media.old='data:image/png;base64,OLD';
 const hits=findSlideMatches(d,'Plan','chart',false,200,false,true,{editableLabels:true}).hits;
 expect(hits).toHaveLength(4);
 expect(replaceSlideMatches(d,hits,'Nowy',true)).toBe(4);
 expect(c.ch).toEqual({type:'column',title:'Nowy tytuł',cats:['Nowy A','Nowy B'],series:[{name:'Nowy seria',vals:[1,0],missing:[false,true]}]});
 expect(c.img).toBeUndefined();expect(c.w).toBe(300);expect(c.h).toBe(200);
 const fresh='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
 await ensureChartPreviews(d,async el=>{expect(el.ch!.title).toBe('Nowy tytuł');return fresh;});
 expect(d.media[c.img!]).toBe(fresh);
 expect(d.media.old).toBe('data:image/png;base64,OLD');
});

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.removeItem('obp.slides.draft.v1');vi.unstubAllGlobals();});
it('P17-035–038 UI exposes current/visible slide filters and explicit metadata/chart scopes without altering the default replace contract',async()=>{
 const d=deck();localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const key=(key:string)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,bubbles:true,cancelable:true}));
 const submit=async(values:string[])=>{
  const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
  values.forEach((v,i)=>{(f.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v;});
  f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  await Promise.resolve();await Promise.resolve();await Promise.resolve();
 };
 key('h');
 await submit(['Plan','Nazwy i opisy obiektów','Nie rozróżniaj','Dowolny fragment','Nowy','Zamień wszystkie wystąpienia','Tylko widoczne slajdy (bez wzorca)']);
 await submit([]);
 const live=((window as any).__slides).deck;
 expect(live.slides[0].els[0].name).toBe('Nowy obiekt');
 expect(live.slides[1].els[0].name).toBe('Plan obiekt');
 expect(live.master.els[0].name).toBe('Plan obiekt');
 key('z');expect(((window as any).__slides).deck.slides[0].els[0].name).toBe('Plan obiekt');
});
