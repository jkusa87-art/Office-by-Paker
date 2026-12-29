import { expect,it } from 'vitest';
import JSZip from 'jszip';
import { newDeck } from '../src/slides/model';
import { exportOdp,importOdp } from '../src/slides/odp';

it('retains circles and ellipses specified by centre and radii in ODP',async()=>{
  const d=newDeck();
  d.slides[0].els=[{id:'a',type:'ellipse',x:10,y:15,w:100,h:50,fill:'#123456',alt:'ellipse'},
    {id:'b',type:'ellipse',x:50,y:80,w:60,h:60,fill:'#234567',alt:'circle'}];
  const z=await JSZip.loadAsync(await exportOdp(d)),path='content.xml';
  let i=0;
  z.file(path,(await z.file(path)!.async('string')).replace(/<draw:custom-shape(.*?)>(.*?)<\/draw:custom-shape>/gs,(_all,attrs,children)=>{
    const stripped=attrs.replace(/svg:(?:x|y|width|height)="[^"]*"/g,'');
    const body=children.replace(/<draw:enhanced-geometry[^>]*\/>/g,'');
    return i++===0
      ? '<draw:ellipse'+stripped+' svg:cx="60pt" svg:cy="40pt" svg:rx="50pt" svg:ry="25pt">'+body+'</draw:ellipse>'
      : '<draw:circle'+stripped+' svg:cx="80pt" svg:cy="110pt" svg:r="30pt">'+body+'</draw:circle>';
  }));
  const back=await importOdp(await z.generateAsync({type:'uint8array'}));
  expect(back.slides[0].els[0]).toMatchObject({type:'ellipse',x:10,y:15,w:100,h:50,fill:'#123456',alt:'ellipse'});
  expect(back.slides[0].els[1]).toMatchObject({type:'ellipse',x:50,y:80,w:60,h:60,fill:'#234567',alt:'circle'});
  expect((await importOdp(await exportOdp(back))).slides[0].els.map(el=>el.type)).toEqual(['ellipse','ellipse']);
});
