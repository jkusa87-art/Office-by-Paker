import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {Slice,Fragment} from '@tiptap/pm/model';
import {createExtensions} from '../src/writer/extensions';
import {tableClipboardText} from '../src/writer/clipboard';
import {mergeDocument} from '../src/writer/mailmerge';
import {resolveChanges,listChanges} from '../src/writer/track';
it('P19-028 missing cells in a ragged table copy as empty rather than duplicate row text',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p></p>'});
 try{
  const {schema}=ed;
  const cell=(value:string)=>schema.node('tableCell',null,[schema.node('paragraph',null,[schema.text(value)])]);
  const table=schema.node('table',null,[schema.node('tableRow',null,[cell('A'),cell('B')]),schema.node('tableRow',null,[cell('C')])]);
  expect(tableClipboardText(new Slice(Fragment.from(table),0,0))).toBe('A\tB\nC\t');
 }finally{ed.destroy();}
});
it('P19-029 merge rejects nonrepresentable XML field data rather than losing it on save',()=>{
 const source={type:'doc',content:[{type:'paragraph',content:[{type:'mergeField',attrs:{name:'A'}}]}]};
 const before=JSON.stringify(source);
 for(const value of ['x\u0000y','x\u000by','\uD800','\uFFFF'])expect(()=>mergeDocument(source,[{A:value}])).toThrow(/Niepoprawne znaki/);
 const result=mergeDocument(source,[{A:'A😀\tB\r\nC'}]);
 expect(result.content![0].content!.map(n=>n.type==='text'?n.text:n.type)).toEqual(['A😀\tB','hardBreak','C']);
 expect(JSON.stringify(source)).toBe(before);
});
it('P19-030 merged letters keep distinct revision identities per record',()=>{
 const source={type:'doc',content:[{type:'paragraph',content:[
  {type:'text',text:'A',marks:[{type:'insertion',attrs:{id:'original',author:'Ewa'}}]},
  {type:'text',text:'B',marks:[{type:'insertion',attrs:{id:'original',author:'Ewa'}}]},
  {type:'text',text:'C',marks:[{type:'deletion',attrs:{id:'_PakerMergeRevision1',author:'Jan'}}]}
 ]}]};
 const merged=mergeDocument(source,[{},{}]);
 const paras=merged.content!.filter(n=>n.type==='paragraph');
 const first=paras[0].content![0].marks![0].attrs?.id,second=paras[1].content![0].marks![0].attrs?.id;
 expect(first).toBe('original');expect(second).not.toBe(first);expect(second).not.toBe('_PakerMergeRevision1');
 expect(paras[1].content![1].marks![0].attrs?.id).toBe(second);
 const ed=new Editor({extensions:createExtensions(),content:merged});
 try{
  const changes=listChanges(ed.state.doc);
  expect(changes.filter(c=>c.kind==='ins')).toHaveLength(2);
  resolveChanges(ed,['ins'+second],true);
  expect(listChanges(ed.state.doc).filter(c=>c.kind==='ins').map(c=>c.id)).toEqual(['original']);
 }finally{ed.destroy();}
});
