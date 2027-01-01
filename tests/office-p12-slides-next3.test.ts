import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, flipSlideElements, resizeDeckCanvas, type Deck, type El } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { htmlToParas, paintSlide, parasToHtml } from '../src/slides/slideapp';
const clean=():Deck=>({...newDeck(),slides:[blankSlide()]});
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...props});
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const imageDeck=()=>{const deck=clean();deck.media.img='data:image/png;base64,'+png;deck.slides[0].els=[shape('p',{type:'image',img:'img',paras:undefined,alt:'Illustration'})];return deck;};
const bytes=(zip:JSZip)=>zip.generateAsync({type:'uint8array'});
const edit=async(zip:JSZip,path:string,fn:(xml:string)=>string)=>{const prev=await zip.file(path)!.async('string'),next=fn(prev);expect(next).not.toBe(prev);zip.file(path,next);};
const cross=async(deck:Deck)=>importOdp(await exportOdp(await importPptx(await exportPptx(deck))));
describe('P12 slides changes 068–075',()=>{
  it('P12-068 preserves nonwrapping shape text in native PPTX and ODP and draws it without wrapping',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Long text with a manual\nline break',{noWrap:true}), shape('Wrapped text',{y:70})];
    const native=await importPptx(await exportPptx(deck));
    expect(native.slides[0].els[0].noWrap).toBe(true);
    const round=await importOdp(await exportOdp(native));
    expect(round.slides[0].els.map(e=>e.noWrap)).toEqual([true,undefined]);
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    expect(box.querySelector<HTMLElement>('.txt p')?.style.whiteSpace).toBe('pre');
  });
  it('P12-069 imports and exports actual paragraph line spacing and retains it during rich-text editing',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Line spacing',{paras:[{runs:[{t:'First'}],lineSpacing:1.75},{runs:[{t:'Second'}],lineSpacing:1.25}]})];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    await edit(zip,'ppt/slides/slide1.xml',s=>s.replace('val="175000"','val="175%"'));
    const native=await importPptx(await bytes(zip));
    expect(native.slides[0].els[0].paras?.map(p=>p.lineSpacing)).toEqual([1.75,1.25]);
    const round=await importOdp(await exportOdp(native));
    const box=document.createElement('div');box.innerHTML=parasToHtml(round.slides[0].els[0].paras!);
    document.body.appendChild(box);
    try{expect(htmlToParas(box).map(p=>p.lineSpacing)).toEqual([1.75,1.25]);}finally{box.remove();}
  });
  it('P12-070 retains distinct paragraph before/after spacing and scales native absolute distances',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Paragraph',{paras:[{runs:[{t:'A'}],spaceBefore:3.5,spaceAfter:9},{runs:[{t:'B'}],spaceBefore:0,spaceAfter:4}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p.map(v=>[v.spaceBefore,v.spaceAfter])).toEqual([[3.5,9],[0,4]]);
    const box=document.createElement('div');box.innerHTML=parasToHtml(p);document.body.appendChild(box);
    try{expect(htmlToParas(box).map(v=>[v.spaceBefore,v.spaceAfter])).toEqual([[3.5,9],[0,4]]);}finally{box.remove();}
    expect(resizeDeckCanvas(round,480,270)).toBe(true);
    expect(p.map(v=>[v.spaceBefore,v.spaceAfter])).toEqual([[1.75,4.5],[0,2]]);
  });
  it('P12-071 native artwork opacity is retained including fully transparent pictures, without fading the outline',async()=>{
    const deck=imageDeck(),pic=deck.slides[0].els[0];pic.opacity=.35;pic.line='#112233';pic.lineW=2;
    deck.slides[0].els.push({...pic,id:'transparent',x:140,opacity:0});
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    await edit(zip,'ppt/slides/slide1.xml',s=>s.replace('amt="35000"','amt="35%"'));
    const native=await importPptx(await bytes(zip));
    const round=await importOdp(await exportOdp(native));
    expect(round.slides[0].els.map(e=>e.opacity)).toEqual([.35,0]);
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    expect(Array.from(box.querySelectorAll('img')).map(e=>e.style.opacity)).toEqual(['0.35','0']);
    expect(parseFloat(box.querySelector<HTMLElement>('.sel-el.image')?.style.borderWidth??'')).toBeCloseTo(2,1);
  });
  it('P12-072 validates a native chart uses an internal chart-type relationship rather than an arbitrary part',async()=>{
    const deck=clean();deck.slides[0].els=[shape('chart',{type:'chart',paras:undefined,ch:{type:'column',title:'Values',cats:['A','B'],series:[{name:'Series',vals:[1,2]}]}})];
    const zip=await JSZip.loadAsync(await exportPptx(deck));
    expect((await importPptx(await bytes(zip))).slides[0].els[0].ch?.cats).toEqual(['A','B']);
    await edit(zip,'ppt/slides/_rels/slide1.xml.rels',s=>s.replace('/relationships/chart"','/relationships/audio"'));
    const kept=(await importPptx(await bytes(zip))).slides[0].els;expect(kept).toHaveLength(1);expect(kept[0].raw).toBeTruthy();expect(kept[0].type).not.toBe('chart');
  });
  it('P12-073 preserves native right triangle shape and its geometry on both presentation formats',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Right triangle',{type:'rightTriangle',fill:'#123456',paras:undefined})];
    const round=await cross(deck),el=round.slides[0].els[0];expect(el.type).toBe('rightTriangle');
    expect(flipSlideElements([el],'fh')).toBe(true);
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    const pts=box.querySelector('polygon')?.getAttribute('points')?.split(' ')??[];
    expect(pts).toHaveLength(3);expect(el.fh).toBe(true);
    expect((await importPptx(await exportPptx(round))).slides[0].els[0]).toMatchObject({type:'rightTriangle',fh:true});
  });
  it('P12-074 preserves native editable six-sided hexagon shape in PPTX and ODP rather than substituting a rectangle',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Hexagon',{type:'hexagon',fill:'#123456'})];
    const round=await cross(deck),e=round.slides[0].els[0];
    expect(e.type).toBe('hexagon');expect(e.paras?.[0].runs[0].t).toBe('Hexagon');
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    expect(box.querySelector('polygon')?.getAttribute('points')?.split(' ')).toHaveLength(6);
    expect(box.querySelector('.txt')?.textContent).toBe('Hexagon');
  });
  it('P12-075 retains dotted and dashed straight lines and arrows with native styles and SVG rendering',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Dashes',{type:'line',dash:'dash',lineW:2,line:'#123456',paras:undefined}),shape('Dots',{type:'arrow',dash:'dot',lineW:2,line:'#123456',paras:undefined})];
    const round=await cross(deck);
    expect(round.slides[0].els.map(e=>[e.type,e.dash])).toEqual([['line','dash'],['arrow','dot']]);
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    const dashValues=Array.from(box.querySelectorAll('line')).map(l=>l.getAttribute('stroke-dasharray')?.split(',').map(Number));
    // ODP writes physical widths in centimetres rounded to three decimals.
    // Verify both the independently imported physical width and the exact
    // SVG dash-to-width ratios, not a rounded hard-coded pixel length.
    const [dashWidth,dotWidth]=round.slides[0].els.map(e=>e.lineW!);
    expect(dashWidth).toBeCloseTo(2,1);expect(dotWidth).toBeCloseTo(2,1);
    expect(dashValues[0]).toEqual([4*dashWidth,2*dashWidth]);
    expect(dashValues[1]).toEqual([dotWidth,2*dotWidth]);
  });
});
