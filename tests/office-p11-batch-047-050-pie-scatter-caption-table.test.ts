// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {closeHistory} from '@tiptap/pm/history';
import {createExtensions} from '../src/writer/extensions';
import {insertCaption} from '../src/writer/fields';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {chartSvg} from '../src/sheets/chart';
import {makeTable,tableEdit} from '../src/slides/model';

it('P11-047: missing pie values do not produce sectors or fictitious zero percentages',()=>{
  const svg=chartSvg({type:'pie',title:'Pie'},{cats:['Missing','Zero','Present'],series:[{name:'S',vals:[99,0,1],missing:[true,false,false]}]},600,300);
  expect(svg).toContain('Missing (—)');
  expect(svg).toContain('Zero (0%)');
  expect(svg).toContain('Present (100%)');
  expect(svg.match(/<circle /g)).toHaveLength(1);
  expect(svg).not.toContain('<path ');
});
it('P11-048: decimal X values are plotted, but hexadecimal and binary text labels are not treated as numbers',()=>{
  const svg=chartSvg({type:'scatter',title:'XY'},{cats:['0x10','1,5','0b11','2e1'],series:[{name:'S',vals:[2,3,4,5]}]},600,300);
  expect(svg.match(/<circle /g)).toHaveLength(2);
  expect(svg).toContain('<title>S: 1.5 ; 3</title>');
  expect(svg).toContain('<title>S: 20 ; 5</title>');
  expect(svg).not.toContain('<title>S: 16 ; 2</title>');
});
it('P11-049: figure captions remain in the containing table cell and survive document round trips',async()=>{
  const make=(html:string)=>{const ed=new Editor({extensions:createExtensions()});ed.commands.setContent(html);return ed;};
  const ed=make('<table><tbody><tr><td><p>Figure</p></td><td><p>Neighbor</p></td></tr></tbody></table><p>After</p>');
  try{
    let at=0;ed.state.doc.descendants((n,p)=>{if(n.isTextblock&&n.textContent==='Figure')at=p+2;});
    expect(at).toBeGreaterThan(0);
    const initial=ed.getJSON();
    ed.commands.setTextSelection(at);
    // The fixture imports content via a history-bearing setContent transaction.
    // Model a separate user action rather than undoing the fixture creation.
    ed.view.dispatch(closeHistory(ed.state.tr));
    insertCaption(ed,'Rysunek');
    const check=(e:Editor)=>{
      const row=e.state.doc.firstChild!.firstChild!,cell=row.firstChild!;
      expect(cell.childCount).toBe(2);
      expect(cell.child(0).textContent).toBe('Figure');
      expect(cell.child(1).firstChild!.text).toBe('Rysunek ');
      expect(cell.child(1).child(1).type.name).toBe('seqField');
      expect(row.child(1).textContent).toBe('Neighbor');
      expect(e.state.doc.lastChild!.textContent).toBe('After');
    };
    check(ed);
    ed.commands.undo();expect(ed.getJSON()).toEqual(initial);
    ed.commands.redo();check(ed);
    for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
      const copy=make((await open(await save(ed.getJSON(),'Caption'))).html);
      try{check(copy);}finally{copy.destroy();}
    }
  }finally{ed.destroy();}
});
it('P11-050: a row edit refuses underflowed dimensions atomically rather than losing table content',()=>{
  const t=makeTable(2,2);t.h=Number.MIN_VALUE;t.cells=[['A','B'],['C']];
  const before=JSON.stringify(t);
  expect(tableEdit(t,'delRow',0)).toBe(false);expect(JSON.stringify(t)).toBe(before);
  expect(tableEdit(t,'addRow')).toBe(false);expect(JSON.stringify(t)).toBe(before);
  t.h=80;tableEdit(t,'delRow',0);expect(t.cells).toEqual([['C','']]);expect(t.h).toBe(40);
});
