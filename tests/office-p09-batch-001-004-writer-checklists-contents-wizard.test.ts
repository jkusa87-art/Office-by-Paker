import { expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { tasksFromHtml, expandToc, type PMNode } from '../src/io/util';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import { openWizard } from '../src/writer/wizard';

const make=(content:string)=>new Editor({extensions:createExtensions(),content});
const taskTree=(ed:Editor)=>{
  const visit=(node:typeof ed.state.doc):unknown[]=>Array.from({length:node.childCount},(_,i)=>{
    const item=node.child(i);
    const subs=[] as unknown[];
    item.forEach(child=>{if(child.type.name==='taskList')subs.push(...visit(child));});
    return [item.firstChild?.textContent,item.attrs.checked,subs];
  });
  const list=ed.state.doc.firstChild!;
  expect(list.type.name).toBe('taskList');
  return visit(list);
};

it('preserves nested checklist hierarchy and checked status during DOCX and ODT export and reopening',async()=>{
  const src=make('<ul data-type="taskList"><li data-type="taskItem" data-checked="true"><p>Parent</p><ul data-type="taskList"><li data-type="taskItem" data-checked="false"><p>Child</p><ul data-type="taskList"><li data-type="taskItem" data-checked="true"><p>Grandchild</p></li></ul></li><li data-type="taskItem" data-checked="true"><p>Second child</p></li></ul></li><li data-type="taskItem" data-checked="false"><p>Sibling</p></li></ul>');
  try {
    const expected=[['Parent',true,[['Child',false,[['Grandchild',true,[]]]],['Second child',true,[]]]],['Sibling',false,[]]];
    expect(taskTree(src)).toEqual(expected);
    for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
      const back=make(tasksFromHtml((await open(await save(src.getJSON(),'Checklist'))).html));
      try {
        expect(taskTree(back)).toEqual(expected);
        expect(back.state.doc.firstChild?.firstChild?.child(1).firstChild?.firstChild?.attrs.indentLeft).toBeNull();
      }finally{back.destroy();}
    }
  }finally{src.destroy();}
});

it('restores checked and unchecked empty tasks even when imported paragraph whitespace is absent',()=>{
  const ed=make(tasksFromHtml('<p>☑</p><p><strong>☐</strong></p><p>☐ Next</p>'));
  try{
    expect(taskTree(ed)).toEqual([['',true,[]],['',false,[]],['Next',false,[]]]);
  }finally{ed.destroy();}
});

it('static contents and list of illustrations omit tracked deleted text without erasing original revisions',()=>{
  const del={type:'deletion',attrs:{id:'d',author:'Ewa',date:'2025-01-01'}};
  const ins={type:'insertion',attrs:{id:'i',author:'Ewa',date:'2025-01-01'}};
  const doc:PMNode={type:'doc',content:[
    {type:'toc'},{type:'lof'},
    {type:'heading',attrs:{level:1},content:[{type:'text',text:'Deleted heading',marks:[del]}]},
    {type:'heading',attrs:{level:1},content:[{type:'text',text:'Real '},{type:'text',text:'old',marks:[del]},{type:'text',text:'heading',marks:[ins]}]},
    {type:'paragraph',content:[{type:'text',text:'Rysunek '},{type:'seqField',attrs:{label:'Rysunek',n:1}},{type:'text',text:': aktualny'},{type:'text',text:' skasowany',marks:[del]}]},
  ]};
  const out=expandToc(doc);
  expect(out.content?.slice(0,4).map(n=>n.content?.map(c=>c.text).join(''))).toEqual(['Spis treści','Real heading','Spis ilustracji','Rysunek 1: aktualny']);
  expect(out.content?.[4].content?.[0].marks).toEqual([del]);
});

it('wizard cannot insert a generated template into a different document replacing the original while it was open',()=>{
  const root=document.createElement('div');document.body.appendChild(root);
  const ed=make('<p>Original</p>');
  try{
    openWizard(root,ed);
    ed.commands.setContent('<p>Another document</p>');
    for(let i=0;i<3;i++)root.querySelector<HTMLButtonElement>('[data-x="next"]')!.click();
    root.querySelector<HTMLButtonElement>('[data-x="tpl"]')!.click();
    expect(ed.getText()).toBe('Another document');
    expect(root.querySelector('.toast')?.textContent).toContain('Dokument się zmienił');
    expect(root.querySelector('.wiz')).not.toBeNull();
  }finally{ed.destroy();root.remove();}
});
