import { expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';

it('imports uniform borderlessness from pasted table CSS without removing ordinary or partial borders',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<table><tr>'+
    '<td style="border:none"><p>None</p></td>'+
    '<td style="border-style:none"><p>Style</p></td>'+
    '<td style="border-top:none;border-right:none;border-bottom:none;border-left:none"><p>All sides</p></td>'+
    '<td style="border:1px solid red"><p>Visible</p></td>'+
    '<td style="border-top:none"><p>Partial</p></td>'+
    '<td><p>Default</p></td></tr></table>'});
  try {
    const attrs:unknown[]=[];
    ed.state.doc.descendants(n=>{if(n.type.name==='tableCell')attrs.push(n.attrs.bd);});
    expect(attrs).toEqual(['none','none','none',null,null,null]);
    expect(ed.getHTML().match(/data-bd="none"/g)).toHaveLength(3);
  } finally {ed.destroy();}
});

