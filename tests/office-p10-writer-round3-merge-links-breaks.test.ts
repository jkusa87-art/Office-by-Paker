import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mergeDocument} from '../src/writer/mailmerge';
import {resolveChanges} from '../src/writer/track';
it('merged record local links target their own bookmark and reserve unresolved anchors',()=>{
 const doc={type:'doc',content:[{type:'paragraph',content:[
  {type:'text',text:'Target',marks:[{type:'bookmark',attrs:{name:'A B'}}]},
  {type:'text',text:'Go',marks:[{type:'link',attrs:{href:'#A%20B'}}]},
  {type:'text',text:'Unknown',marks:[{type:'link',attrs:{href:'#_PakerMerge1'}}]},
  {type:'text',text:'External',marks:[{type:'link',attrs:{href:'https://example.com/#A%20B'}}]},
 ]}]};
 const merged=mergeDocument(doc,[{},{}]);
 const paragraphs=merged.content!.filter(n=>n.type==='paragraph');
 const content=paragraphs[1].content!;
 const target=content[0].marks![0].attrs?.name;
 expect(target).not.toBe('A B');expect(target).not.toBe('_PakerMerge1');
 expect(content[1].marks![0].attrs?.href).toBe('#'+target);
 expect(content[2].marks![0].attrs?.href).toBe('#_PakerMerge1');expect(content[3].marks![0].attrs?.href).toBe('https://example.com/#A%20B');
 expect(paragraphs[0].content![1].marks![0].attrs?.href).toBe('#A%20B');
});
it('multiline merge fields retain revision marks on created hard breaks, so accepting deletion removes all its content',()=>{
 const doc={type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Keep'},{type:'mergeField',attrs:{name:'Field'},marks:[{type:'deletion',attrs:{id:'d',author:'Ewa'}}]}]}]};
 const result=mergeDocument(doc,[{Field:'A\r\nB'}]);
 expect(result.content![0].content!.find(n=>n.type==='hardBreak')?.marks?.map(m=>m.type)).toContain('deletion');
 const ed=new Editor({extensions:createExtensions(),content:result});
 try{resolveChanges(ed,null,true);expect(ed.getText()).toBe('Keep');expect(ed.getHTML()).not.toContain('<br>');}finally{ed.destroy();}
});
