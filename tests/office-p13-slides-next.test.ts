import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, resizeDeckCanvas, type Deck, type El } from '../src/slides/model';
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
describe('P13 slide compatibility improvements 029–036',()=>{
  it('P13-029 preserves native bullet hierarchy rather than flattening distinct indentation levels',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Bullets',{paras:[{runs:[{t:'First'}],bullet:true},{runs:[{t:'Nested'}],bullet:true,bulletLevel:2},{runs:[{t:'Sub'}],bullet:true,bulletLevel:1}]})];
    const native=await cross(deck),p=native.slides[0].els[0].paras!;
    expect(p.map(v=>[v.runs.map(r=>r.t).join(''),v.bullet,v.bulletLevel])).toEqual([['First',true,undefined],['Nested',true,2],['Sub',true,1]]);
    const editor=document.createElement('div');editor.innerHTML=parasToHtml(p);
    expect(editor.querySelector<HTMLElement>('[data-bullet-level="2"]')?.style.marginLeft).toBe('81px');
    expect(roundTripEditing(p).map(v=>v.bulletLevel)).toEqual([undefined,2,1]);
  });
  it('P13-030 keeps native custom bullet symbols independent of normal bullets and editable text',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Glyphs',{paras:[{runs:[{t:'Point'}],bullet:true,bulletChar:'→'},{runs:[{t:'Checked'}],bullet:true,bulletChar:'✓'},{runs:[{t:'Standard'}],bullet:true}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p.map(v=>v.bulletChar)).toEqual(['→','✓',undefined]);
    const editor=document.createElement('div');editor.innerHTML=parasToHtml(p);
    expect(editor.querySelector('[data-bullet-char="→"]')).toBeTruthy();
    expect(roundTripEditing(p).map(v=>[v.bulletChar,v.runs.map(r=>r.t).join('')])).toEqual([['→','Point'],['✓','Checked'],[undefined,'Standard']]);
  });
  it('P13-031 preserves physical left/right paragraph indentation and hanging first-line indent through edit/scale',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Indent',{paras:[{runs:[{t:'Indented'}],indentLeft:36,indentRight:8,firstLineIndent:-5}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p[0]).toMatchObject({indentLeft:36,indentRight:8,firstLineIndent:-5});
    expect(roundTripEditing(p)[0]).toMatchObject({indentLeft:36,indentRight:8,firstLineIndent:-5});
    const editor=document.createElement('div');editor.innerHTML=parasToHtml(p);const block=editor.querySelector('p')!;
    expect([block.style.marginLeft,block.style.marginRight,block.style.textIndent]).toEqual(['36px','8px','-5px']);
    expect(resizeDeckCanvas(round,480,270)).toBe(true);
    expect(p[0]).toMatchObject({indentLeft:18,indentRight:4,firstLineIndent:-2.5});
  });
  it('P13-032 preserves uppercase and small-caps styling without rewriting underlying text',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Caps',{paras:[{runs:[{t:'Mixed',caps:'all'},{t:' Small',caps:'small'},{t:' Normal'}]}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p[0].runs.map(r=>[r.t,r.caps])).toEqual([['Mixed','all'],[' Small','small'],[' Normal',undefined]]);
    const editor=document.createElement('div');editor.innerHTML=parasToHtml(p);
    expect(editor.querySelectorAll('span')[0].style.textTransform).toBe('uppercase');expect(editor.querySelectorAll('span')[1].style.fontVariant).toBe('small-caps');
    expect(roundTripEditing(p)[0].runs.map(r=>r.caps)).toEqual(['all','small',undefined]);
  });
  it('P13-033 preserves independently highlighted runs without painting unhighlighted text',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Highlight',{paras:[{runs:[{t:'A',highlight:'#ffee00'},{t:'B'},{t:'C',highlight:'#99ddff'}]}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p[0].runs.map(r=>r.highlight)).toEqual(['#ffee00',undefined,'#99ddff']);
    const editor=document.createElement('div');editor.innerHTML=parasToHtml(p);
    expect(editor.querySelectorAll('span')[0].style.backgroundColor).toBe('rgb(255, 238, 0)');
    expect(roundTripEditing(p)[0].runs.map(r=>r.highlight)).toEqual(['#ffee00',undefined,'#99ddff']);
  });
  it('P13-034 retains native double and wavy underline variants in editable runs',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Underscore',{paras:[{runs:[{t:'Double',u:true,underlineStyle:'double'},{t:'Wave',u:true,underlineStyle:'wave'},{t:'Single',u:true}]}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p[0].runs.map(r=>[r.u,r.underlineStyle])).toEqual([[true,'double'],[true,'wave'],[true,undefined]]);
    expect(roundTripEditing(p)[0].runs.map(r=>[r.u,r.underlineStyle])).toEqual([[true,'double'],[true,'wave'],[true,undefined]]);
  });
  it('P13-035 retains double strikethrough independently of a different underline variant',async()=>{
    const deck=clean();deck.slides[0].els=[shape('Strike',{paras:[{runs:[{t:'Both',u:true,underlineStyle:'wave',strike:true,strikeStyle:'double'},{t:'One',strike:true}]}]})];
    const round=await cross(deck),p=round.slides[0].els[0].paras!;
    expect(p[0].runs[0]).toMatchObject({u:true,underlineStyle:'wave',strike:true,strikeStyle:'double'});
    const edited=roundTripEditing(p)[0].runs;
    expect(edited[0]).toMatchObject({u:true,underlineStyle:'wave',strike:true,strikeStyle:'double'});
    expect(edited[1]).toMatchObject({t:'One',strike:true});expect(edited[1].strikeStyle).toBeUndefined();
  });
  it('P13-036 preserves safe whole-object links in native formats and makes them interactive only in a show',async()=>{
    const deck=clean();
    deck.slides[0].els=[shape('Link',{type:'rect',href:'https://example.org/object',paras:[{runs:[{t:'Text link',href:'https://example.org/inline'}]}]}),shape('Unsafe',{x:160,href:'javascript:alert(1)'})];
    const round=await cross(deck),e=round.slides[0].els;
    expect(e[0].href).toBe('https://example.org/object');expect(e[0].paras?.[0].runs[0].href).toBe('https://example.org/inline');expect(e[1].href).toBeUndefined();
    const box=document.createElement('div');paintSlide(box,round,round.slides[0]);
    expect(box.querySelector('.object-link')).toBeNull();
    paintSlide(box,round,round.slides[0],undefined,true);
    const object=box.querySelector<HTMLAnchorElement>('.object-link')!;
    expect(object.getAttribute('href')).toBe('https://example.org/object');expect(object.rel).toBe('noopener noreferrer');
    expect(box.querySelector<HTMLAnchorElement>('.txt a')?.getAttribute('href')).toBe('https://example.org/inline');
    const zip=await JSZip.loadAsync(await exportPptx(round));
    expect(await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')).toContain('Target="https://example.org/object"');
  });
});
