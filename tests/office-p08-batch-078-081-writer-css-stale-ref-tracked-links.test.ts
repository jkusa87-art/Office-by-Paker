import { expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { insertRef, refTargets, listBookmarks } from '../src/writer/fields';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import JSZip from 'jszip';

const make=(content:string)=>new Editor({extensions:createExtensions(),content});

it('preserves imported HTML paragraph margins and indents as editable Office formatting', async()=>{
  const ed=make('<p style="margin-top:16px;margin-bottom:6pt;margin-left:1in;margin-right:10mm;text-indent:-.5cm">Tekst</p>');
  const expected={spaceBefore:12,spaceAfter:6,indentLeft:2.54,indentRight:1,indentFirst:-0.5};
  try {
    expect(ed.state.doc.firstChild?.attrs).toMatchObject(expected);
    for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
      const back=make((await open(await save(ed.getJSON(),'Format'))).html);
      try {
        expect(back.state.doc.firstChild?.attrs).toMatchObject({...expected,spaceAfter:null});
      }finally{back.destroy();}
    }
    ed.commands.setContent('<p data-sb="7" style="margin-top:99pt">Własny</p>');
    expect(ed.state.doc.firstChild?.attrs.spaceBefore).toBe(7);
  }finally{ed.destroy();}
});

it('preserves CSS line heights from HTML for both relative and absolute values',()=>{
  const ed=make('<p style="line-height:180%">A</p><p style="line-height:24px">B</p><p style="line-height:1.2">C</p><p data-lh="2" style="line-height:17pt">D</p>');
  try {
    expect(ed.state.doc.content.content.map(n=>n.attrs.lineHeight)).toEqual(['1.5','18pt','1','2']);
  }finally{ed.destroy();}
});

it('does not silently link a stale heading target to different text occupying the same offsets',()=>{
  const ed=make('<h1>Stary</h1><p>Cel</p>');
  try{
    const stale=refTargets(ed.state.doc).find(x=>x.kind==='heading')!;
    ed.commands.setContent('<h1>Nowy!</h1><p>Cel</p>');
    ed.commands.setTextSelection(ed.state.doc.content.size-1);
    const before=ed.getJSON();
    insertRef(ed,stale);
    expect(ed.getJSON()).toEqual(before);
    expect(listBookmarks(ed.state.doc)).toHaveLength(0);
    const current=refTargets(ed.state.doc).find(x=>x.kind==='heading')!;
    insertRef(ed,current);
    expect(listBookmarks(ed.state.doc)).toHaveLength(1);
    expect(ed.getHTML()).toContain('data-xref');
  }finally{ed.destroy();}
});

it('retains insertion and deletion revisions around links during DOCX export and reopening',async()=>{
  const ed=new Editor({extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[
    {type:'text',text:'Dodany',marks:[{type:'link',attrs:{href:'https://example.com/new'}},{type:'insertion',attrs:{id:'a',author:'Ewa',date:'2025-01-01T00:00:00Z'}}]},
    {type:'text',text:' '},
    {type:'text',text:'Usunięty',marks:[{type:'link',attrs:{href:'https://example.com/old'}},{type:'deletion',attrs:{id:'b',author:'Ewa',date:'2025-01-01T00:00:00Z'}}]}
  ]}]}});
  try {
    const bytes=await exportDocx(ed.getJSON(),'Śledzenie');
    const xml=await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:ins\b[^>]*>\s*<w:hyperlink\b[\s\S]*?Dodany[\s\S]*?<\/w:hyperlink>\s*<\/w:ins>/);
    expect(xml).toMatch(/<w:del\b[^>]*>\s*<w:hyperlink\b[\s\S]*?<w:delText[^>]*>Usunięty<\/w:delText>[\s\S]*?<\/w:hyperlink>\s*<\/w:del>/);
    const back=make((await importDocx(bytes)).html);
    try {
      const byText=new Map<string,string[]>();
      back.state.doc.descendants(n=>{if(n.isText)byText.set(n.text!,n.marks.map(m=>m.type.name));});
      expect(byText.get('Dodany')).toEqual(expect.arrayContaining(['link','insertion']));
      expect(byText.get('Usunięty')).toEqual(expect.arrayContaining(['link','deletion']));
    }finally{back.destroy();}
  }finally{ed.destroy();}
});
