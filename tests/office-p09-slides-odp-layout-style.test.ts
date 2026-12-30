import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { blankSlide,newDeck,makeTable,slideBg } from '../src/slides/model';
import { importOdp,exportOdp } from '../src/slides/odp';

async function editXml(d:ReturnType<typeof newDeck>, file:string, edit:(s:string)=>string) {
  const z=await JSZip.loadAsync(await exportOdp(d));
  z.file(file,edit(await z.file(file)!.async('string')));
  return importOdp(await z.generateAsync({type:'uint8array'}));
}
it('inherits default graphical outlines and fills on basic ODP shapes while honoring explicit overrides',async()=>{
  const d=newDeck();
  d.slides[0].els=[
    {id:'a',type:'rect',x:10,y:15,w:100,h:50,fill:'#aaaaaa'},
    {id:'b',type:'rect',x:20,y:25,w:70,h:30,fill:'#bbccdd',line:'#112233',lineW:2},
  ];
  const z=await JSZip.loadAsync(await exportOdp(d));
  const content=(await z.file('content.xml')!.async('string')).replace(/(<draw:custom-shape) draw:style-name="[^"]+"/,'$1');
  expect(content).toMatch(/<draw:custom-shape svg:x=/);
  z.file('content.xml',content);
  const styles=await z.file('styles.xml')!.async('string');
  z.file('styles.xml',styles.replace('</style:default-style>','<style:graphic-properties draw:fill="solid" draw:fill-color="#326699" draw:stroke="solid" svg:stroke-color="#112244" svg:stroke-width="3pt"/></style:default-style>'));
  const back=await importOdp(await z.generateAsync({type:'uint8array'}));
  expect(back.slides[0].els[0]).toMatchObject({fill:'#326699',line:'#112244',lineW:3});
  expect(back.slides[0].els[1]).toMatchObject({fill:'#bbccdd',line:'#112233'});
  expect(back.slides[0].els[1].lineW).toBeCloseTo(2,1);
});
it('keeps alternate ODP master decorations and white background without leaking the original master',async()=>{
  const d=newDeck();d.master={bg:'#102030',els:[{id:'m',type:'rect',x:10,y:15,w:100,h:50,fill:'#223344',alt:'First logo'}]};
  d.slides=[blankSlide(),{els:[{id:'t',type:'text',x:20,y:25,w:300,h:80,paras:[{runs:[{t:'Second slide'}]}]}]},{els:[],hideMaster:true}];
  const z=await JSZip.loadAsync(await exportOdp(d));
  const styles=await z.file('styles.xml')!.async('string');
  const master=styles.match(/<style:master-page [\s\S]*?<\/style:master-page>/)![0];
  const alternate=master.replace('style:name="Default"','style:name="Other"').replace(/(<style:master-page[^>]*?) draw:style-name="[^"]+"/,'$1').replace('First logo','Other logo');
  z.file('styles.xml',styles.replace('</office:master-styles>',alternate+'</office:master-styles>'));
  let i=0;
  const content=await z.file('content.xml')!.async('string');
  z.file('content.xml',content.replace(/draw:master-page-name="Default"/g,m=>i++? 'draw:master-page-name="Other"':m));
  const back=await importOdp(await z.generateAsync({type:'uint8array'}));
  expect(back.master?.els[0].alt).toBe('First logo');
  expect(slideBg(back,back.slides[0])).toBe('#102030');
  expect(back.slides[1].hideMaster).toBe(true);
  expect(slideBg(back,back.slides[1])).toBe('#ffffff');
  expect(back.slides[1].els[0].alt).toBe('Other logo');
  expect(back.slides[1].els[1].paras![0].runs[0].t).toBe('Second slide');
  expect(back.slides[2].els).toHaveLength(0);
  expect((await importOdp(await exportOdp(back))).slides[1].els[0].alt).toBe('Other logo');
});
it('chooses a visible explicit side over an ODP border:none shorthand, and honors all four none overrides',async()=>{
  const d=newDeck(), first=makeTable(2,2), second=makeTable(2,2);
  first.lineW=0;second.lineW=3;second.line='#345678';d.slides[0].els=[first,second];
  const back=await editXml(d,'content.xml',xml=>xml
    .replace(/fo:border="none"/g,'fo:border="none" fo:border-left="2pt solid #224466"')
    .replace(/fo:border="3pt solid #345678"/gi,'fo:border="3pt solid #345678" fo:border-left="none" fo:border-right="none" fo:border-top="none" fo:border-bottom="none"'));
  expect(back.slides[0].els[0]).toMatchObject({line:'#224466',lineW:2});
  expect(back.slides[0].els[1].lineW).toBe(0);
});
it('keeps editable ODP text instead of choosing its raster alternate presentation',async()=>{
  const d=newDeck();
  d.media.img='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  d.slides=[{els:[{id:'txt',type:'text',x:20,y:25,w:300,h:80,paras:[{runs:[{t:'Editable content'}]}]}]},{els:[{id:'img',type:'image',x:10,y:10,w:100,h:100,img:'img'}]}];
  const back=await editXml(d,'content.xml',xml=>{
    const alt=xml.match(/<draw:image [^>]+\/>/)![0];
    return xml.replace('<draw:text-box>',alt+'<draw:text-box>');
  });
  expect(back.slides[0].els[0]).toMatchObject({type:'text',paras:[{runs:[{t:'Editable content'}]}]});
  expect(back.slides[1].els[0].type).toBe('image');
});
