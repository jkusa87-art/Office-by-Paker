import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportOdp,importOdp } from '../src/slides/odp';

it('inherits the default ODP paragraph text style while allowing explicit paragraph and run overrides',async()=>{
  const deck=newDeck();
  deck.slides[0].els=[{id:'a',type:'text',x:10,y:15,w:300,h:200,paras:[
    {runs:[{t:'Default'}]},
    {align:'center',runs:[{t:'Override',size:14,color:'#445566',font:'Arial'}]}
  ]}];
  const z=await JSZip.loadAsync(await exportOdp(deck));
  const stylePath='styles.xml',contentPath='content.xml';
  z.file(stylePath,(await z.file(stylePath)!.async('string')).replace('</office:styles>',
    '<style:default-style style:family="paragraph"><style:paragraph-properties fo:text-align="end"/><style:text-properties fo:font-size="29pt" fo:font-family="Noto Sans" fo:color="#112233"/></style:default-style></office:styles>'));
  z.file(contentPath,(await z.file(contentPath)!.async('string')).replace(/<text:p text:style-name="[^"]+">Default<\/text:p>/,'<text:p>Default</text:p>'));
  const d=await importOdp(await z.generateAsync({type:'uint8array'}));
  expect(d.slides[0].els[0].paras).toEqual([
    expect.objectContaining({align:'right',runs:[expect.objectContaining({t:'Default',size:29,color:'#112233',font:'Noto Sans'})]}),
    expect.objectContaining({align:'center',runs:[expect.objectContaining({t:'Override',size:14,color:'#445566',font:'Arial'})]})
  ]);
});
