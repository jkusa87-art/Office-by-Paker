// @vitest-environment jsdom
import {it,expect,vi,afterEach} from 'vitest';
import {chartSvg} from '../src/sheets/chart';
import {sparkSvg} from '../src/sheets/rules';
import {mergeDocument} from '../src/writer/mailmerge';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck} from '../src/slides/model';
import {parseSeparated} from '../src/sheets/csv';

afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();
});
it('P11-071: compact charts retain a positive logical plot in their actual requested dimensions',()=>{
  const data={cats:['1','2'],series:[{name:'A',vals:[1,3]},{name:'B',vals:[2,4]}]};
  for(const type of ['column','bar','line','area','scatter','pie'] as const){
    const doc=new DOMParser().parseFromString(chartSvg({type,title:'Title'},data,40,30),'image/svg+xml');
    const svg=doc.documentElement;
    expect(svg.getAttribute('width')).toBe('40');expect(svg.getAttribute('height')).toBe('30');
    expect(svg.getAttribute('viewBox')).toBe('0 0 240 160');
    expect(doc.querySelector('parsererror')).toBeNull();
    for(const el of Array.from(svg.querySelectorAll('rect'))){
      expect(Number(el.getAttribute('width'))).toBeGreaterThanOrEqual(0);
      expect(Number(el.getAttribute('height'))).toBeGreaterThanOrEqual(0);
    }
    expect(svg.outerHTML).not.toMatch(/NaN|Infinity/);
  }
  expect(chartSvg({type:'column',title:''},data,400,260)).toContain('viewBox="0 0 400 260"');
});
it('P11-072: copying a one-column slide table retains a final blank record and an entirely blank cell',async()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main')),deck=newDeck();
  deck.slides[0].els=[{id:'one',type:'table',x:10,y:10,w:100,h:80,cells:[['A'],['']]}];
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
  await mountSlides(root,null);
  document.dispatchEvent(new KeyboardEvent('keydown',{key:'a',ctrlKey:true,cancelable:true,bubbles:true}));
  const values=new Map<string,string>();
  document.dispatchEvent(Object.assign(new Event('copy',{bubbles:true,cancelable:true}),{clipboardData:{files:[],setData:(k:string,v:string)=>values.set(k,v),getData:(k:string)=>values.get(k)??''}}));
  expect(values.get('text/plain')).toBe('A\n""');
  expect(parseSeparated(values.get('text/plain')!,'\t')).toEqual([['A'],['']]);
});
it('P11-073: source mail-merge traversal rejects a recursive/deep structure before expansion',()=>{
  type J={type:string;content?:J[];text?:string};
  const cyclic:J={type:'doc'};cyclic.content=[cyclic];
  expect(()=>mergeDocument(cyclic,[{}])).toThrow('Dokument seryjny jest za duży');
  let child:J={type:'paragraph'};
  for(let i=0;i<300;i++)child={type:'blockquote',content:[child]};
  expect(()=>mergeDocument({type:'doc',content:[child]},[{}])).toThrow('Dokument seryjny jest za duży');
  expect(mergeDocument({type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'ok'}]}]},[{}]).content?.length).toBe(1);
});
it('P11-074: dense column sparklines do not serialize every bar as zero-width or collapse distinct X positions',()=>{
  const svg=sparkSvg(Array.from({length:2000},(_,i)=>i%9+1),'column','#123456');
  const widths=Array.from(svg.matchAll(/<rect[^>]*width="([^"]+)"/g),m=>Number(m[1]));
  const xs=Array.from(svg.matchAll(/<rect x="([^"]+)"/g),m=>Number(m[1]));
  expect(widths).toHaveLength(2000);expect(widths.every(w=>w>0)).toBe(true);
  expect(new Set(xs).size).toBe(2000);
});
