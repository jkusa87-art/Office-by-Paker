import { describe, expect, it } from 'vitest';
import { blankSlide, newDeck, resizeDeckCanvas, flipSlideElements, type Deck, type El } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { htmlToParas, paintSlide, parasToHtml } from '../src/slides/slideapp';
const clean=():Deck=>({...newDeck(),slides:[blankSlide()]});
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],...props});
const cross=async(deck:Deck)=>importOdp(await exportOdp(await importPptx(await exportPptx(deck))));
const roundTripEditing=(paras:NonNullable<El['paras']>)=>{
  const root=document.body.appendChild(document.createElement('div'));
  root.innerHTML=parasToHtml(paras,true);
  try{return htmlToParas(root);}finally{root.remove();}
};
describe('P12 slides changes 096–100',()=>{
  it('P12-096 retains mixed native run languages in PPTX and ODP and in screen-reader/editor markup',async()=>{
    const deck=clean();
    deck.slides[0].els=[shape('Languages',{paras:[{runs:[{t:'Hello ',lang:'en-US'},{t:'Grüße',lang:'de-DE'},{t:' Salut',lang:'fr-FR'}]}]})];
    const native=await cross(deck),p=native.slides[0].els[0].paras!;
    expect(p[0].runs.map(r=>r.lang)).toEqual(['en-US','de-DE','fr-FR']);
    expect(parasToHtml(p)).toContain('lang="de-DE"');
    expect(roundTripEditing(p)[0].runs.map(r=>r.lang)).toEqual(['en-US','de-DE','fr-FR']);
    expect((await importPptx(await exportPptx(native))).slides[0].els[0].paras?.[0].runs.map(r=>r.lang)).toEqual(['en-US','de-DE','fr-FR']);
    expect(parasToHtml([{runs:[{t:'Test',lang:'" onclick="alert(1)'}]}])).not.toContain('onclick');
  });
  it('P12-097 preserves dashed/dotted outlines of closed shapes and draws both CSS and polygon outlines',async()=>{
    const deck=clean();
    deck.slides[0].els=[shape('Box',{type:'rect',fill:'#ffffff',line:'#112233',lineW:2,dash:'dash'}),shape('Ellipse',{type:'ellipse',line:'#445566',lineW:2,dash:'dot',x:160}),shape('Triangle',{type:'triangle',line:'#445566',lineW:2,dash:'dot',x:320})];
    const round=await cross(deck);
    expect(round.slides[0].els.map(e=>e.dash)).toEqual(['dash','dot','dot']);
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    expect(box.querySelector<HTMLElement>('.sel-el.rect')?.style.borderStyle).toBe('dashed');
    expect(box.querySelector<HTMLElement>('.sel-el.ellipse')?.style.borderStyle).toBe('dotted');
    expect(parseFloat(box.querySelector('polygon')?.getAttribute('stroke-dasharray')??'')).toBeCloseTo(2,1);
  });
  it('P12-098 preserves absolute native line spacing in points alongside other percentage paragraphs',async()=>{
    const deck=clean();
    deck.slides[0].els=[shape('Spacing',{paras:[{runs:[{t:'Fixed'}],lineSpacingPt:24.5},{runs:[{t:'Percent'}],lineSpacing:1.75}]})];
    const round=await cross(deck),paras=round.slides[0].els[0].paras!;
    expect(paras.map(p=>[p.lineSpacingPt,p.lineSpacing])).toEqual([[24.5,undefined],[undefined,1.75]]);
    expect(roundTripEditing(paras).map(p=>[p.lineSpacingPt,p.lineSpacing])).toEqual([[24.5,undefined],[undefined,1.75]]);
    expect(resizeDeckCanvas(round,480,270)).toBe(true);
    expect(paras.map(p=>[p.lineSpacingPt,p.lineSpacing])).toEqual([[12.25,undefined],[undefined,1.75]]);
  });
  it('P12-099 preserves both expanded and condensed character tracking across formats and editing',async()=>{
    const deck=clean();
    deck.slides[0].els=[shape('Tracking',{paras:[{runs:[{t:'Expanded',tracking:2.25},{t:'Condensed',tracking:-1.5},{t:'Normal',tracking:0}]}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p[0].runs.map(r=>r.tracking)).toEqual([2.25,-1.5,0]);
    expect(roundTripEditing(p)[0].runs.map(r=>r.tracking)).toEqual([2.25,-1.5,0]);
    expect(resizeDeckCanvas(round,480,270)).toBe(true);
    expect(p[0].runs.map(r=>r.tracking)).toEqual([1.125,-.75,0]);
  });
  it('P12-100 retains an editable native parallelogram with readable text, geometry and mirroring',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Process',{type:'parallelogram',fill:'#669933'})];
    const round=await cross(deck),el=round.slides[0].els[0];
    expect(el.type).toBe('parallelogram');expect(el.paras?.[0].runs[0].t).toBe('Process');
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    const original=box.querySelector('polygon')?.getAttribute('points')??'';
    expect(original.split(' ')).toHaveLength(4);expect(original.split(' ')[0]).not.toBe('0,0');
    expect(flipSlideElements([el],'fh')).toBe(true);paintSlide(box,round,round.slides[0]);
    expect(box.querySelector('polygon')?.getAttribute('points')).not.toBe(original);
    expect((await importOdp(await exportOdp(round))).slides[0].els[0]).toMatchObject({type:'parallelogram',fh:true});
  });
});
