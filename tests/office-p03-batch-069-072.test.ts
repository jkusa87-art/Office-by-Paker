import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importOdp } from '../src/slides/odp';

const ns = (name:string, suffix=name) => 'xmlns:'+name+'="urn:oasis:names:tc:opendocument:xmlns:'+suffix+':1.0"';
const decl = [ns('office'),ns('style'),ns('draw','drawing'),ns('text'),ns('table'),ns('svg','svg-compatible'),ns('fo','xsl-fo-compatible'),ns('presentation'),'xmlns:x="urn:example:foreign"'].join(' ');
const frame = 'svg:x="1cm" svg:y="1cm" svg:width="10cm" svg:height="5cm"';
async function load(shapes:string, styles='') {
  const z = new JSZip();
  z.file('content.xml','<office:document-content '+decl+'><office:automatic-styles>'+styles+'</office:automatic-styles><office:body><office:presentation><draw:page>'+shapes+'</draw:page></office:presentation></office:body></office:document-content>');
  return importOdp(await z.generateAsync({type:'uint8array'}));
}
const style=(name:string,family:string,props:string)=>'<style:style style:name="'+name+'" style:family="'+family+'">'+props+'</style:style>';
it('P03-069: ODP presentation font properties survive graphic style overlay', async()=>{
  const deck=await load('<draw:frame '+frame+' presentation:style-name="P" draw:style-name="G"><draw:text-box><text:p>Title</text:p></draw:text-box></draw:frame>',
    style('P','presentation','<style:text-properties fo:font-size="32pt" fo:font-weight="bold" fo:color="#112233"/>')+
    style('G','graphic','<style:text-properties fo:font-style="italic" fo:color="#445566"/>'));
  expect(deck.slides[0].els[0].paras?.[0].runs[0]).toMatchObject({t:'Title',size:32,b:true,i:true,color:'#445566'});
});
it('P03-070: ODP ignores foreign style property lookalikes rather than overwriting genuine typography', async()=>{
  const deck=await load('<draw:frame '+frame+'><draw:text-box><text:p text:style-name="P">Text</text:p></draw:text-box></draw:frame>',
    style('P','paragraph','<style:text-properties fo:font-size="20pt"/><x:text-properties fo:font-size="99pt"/>'));
  expect(deck.slides[0].els[0].paras?.[0].runs[0].size).toBe(20);
});
it('P03-071: invalid negative ODP table dimensions do not corrupt normalized row or column shares', async()=>{
  const col=(s:string)=>'<table:table-column table:style-name="'+s+'"/>';
  const row=(s:string)=>'<table:table-row table:style-name="'+s+'"><table:table-cell><text:p>A</text:p></table:table-cell><table:table-cell><text:p>B</text:p></table:table-cell></table:table-row>';
  const deck=await load('<draw:frame '+frame+'><table:table>'+col('C1')+col('C2')+row('R1')+row('R2')+'</table:table></draw:frame>',
    style('C1','table-column','<style:table-column-properties style:column-width="4cm"/>')+
    style('C2','table-column','<style:table-column-properties style:column-width="-2cm"/>')+
    style('R1','table-row','<style:table-row-properties style:row-height="2cm"/>')+
    style('R2','table-row','<style:table-row-properties style:row-height="-1cm"/>'));
  const e=deck.slides[0].els[0];
  expect(e.cells).toEqual([['A','B'],['A','B']]);
  for(const shares of [e.colW,e.rowH]){
    expect(shares).toHaveLength(2);
    expect(shares![0]).toBeCloseTo(0.4);
    expect(shares![1]).toBeCloseTo(0.6);
  }
});
it('P03-072: ODP custom shape geometry is selected from drawing namespace',async()=>{
  const deck=await load('<draw:custom-shape '+frame+'><x:enhanced-geometry draw:type="ellipse"/><draw:enhanced-geometry draw:type="diamond"/></draw:custom-shape>');
  expect(deck.slides[0].els[0].type).toBe('diamond');
});
