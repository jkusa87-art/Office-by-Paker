import { expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { listChanges, resolveChanges } from '../src/writer/track';
import { titleBlocks } from '../src/writer/titlepage';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import JSZip from 'jszip';

const make=(content:string)=>new Editor({extensions:createExtensions(),content});

it('ODT preserves distinct deleted text when a single revision id covers disjoint ranges and paragraphs',async()=>{
  const ed=make('<p>A<span data-del data-id="x" data-author="Ewa">First</span>B<span data-del data-id="x" data-author="Ewa">Second</span>C</p><p>D<span data-del data-id="x" data-author="Ewa">Third</span>E</p>');
  try {
    const bytes=await exportOdt(ed.getJSON(),'Revisions');
    const xml=await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
    const ids=Array.from(xml.matchAll(/<text:change text:change-id="([^"]+)"/g),m=>m[1]);
    expect(ids).toHaveLength(3);
    expect(new Set(ids).size).toBe(3);
    const back=make((await importOdt(bytes)).html);
    try{
      expect(listChanges(back.state.doc).map(c=>c.text)).toEqual(['First','Second','Third']);
      expect(back.getText()).toContain('AFirstBSecondC');
      expect(back.getText()).toContain('DThirdE');
      resolveChanges(back,null,true);
      expect(back.getText()).toContain('ABC');
      expect(back.getText()).toContain('DE');
    }finally{back.destroy();}
  }finally{ed.destroy();}
});

it('ODT retains bold, italic and hyperlinks of deleted text in its revision and when rejecting the deletion',async()=>{
  const ed=make('<p>Before <span data-del data-id="d"><strong>Bold</strong> <em><a href="https://example.com/">linked</a></em></span> after</p>');
  try{
    const bytes=await exportOdt(ed.getJSON(),'Tracked formatting');
    const html=(await importOdt(bytes)).html;
    const back=make(html);
    try{
      const byText=new Map<string,string[]>();
      back.state.doc.descendants(n=>{if(n.isText)byText.set(n.text!,n.marks.map(m=>m.type.name));});
      expect(byText.get('Bold')).toEqual(expect.arrayContaining(['deletion','bold']));
      expect(byText.get('linked')).toEqual(expect.arrayContaining(['deletion','italic','link']));
      resolveChanges(back,null,false);
      const restored=new Map<string,readonly string[]>();
      back.state.doc.descendants(n=>{if(n.isText)restored.set(n.text!,n.marks.map(m=>m.type.name));});
      expect(restored.get('Bold')).toContain('bold');
      expect(restored.get('linked')).toEqual(expect.arrayContaining(['italic','link']));
      expect(back.getHTML()).toContain('href="https://example.com/"');
      expect(listChanges(back.state.doc)).toHaveLength(0);
    }finally{back.destroy();}
  }finally{ed.destroy();}
});

it('title-page templates omit whitespace-only fields rather than creating empty spaced title and author blocks',()=>{
  const values={title:'  ',subtitle:'  \t',author:'  ',org:'   Firma A   ',date:' 2026 '};
  for(const id of ['center','left','thesis']){
    const blocks=titleBlocks(id,values);
    expect(blocks).toHaveLength(3);
    expect(blocks.map(b=>b.type)).toEqual(['paragraph','paragraph','pageBreak']);
    expect(blocks.slice(0,2).map(b=>(b.content as {text:string}[])[0].text)).toEqual(['Firma A','2026']);
  }
  expect(titleBlocks('center',{title:'  ',subtitle:' ',author:' ',org:' ',date:' '})).toEqual([]);
});
