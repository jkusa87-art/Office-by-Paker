import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {calcHtml} from '../src/writer/clipboard';
it('preserves cell-level typography while respecting explicit inline overrides',()=>{
 const html=calcHtml('<table><tbody><tr><td style="font-family:Arial;font-size:20px;color:red"><p>A <span style="color:blue">B</span></p></td><td>Plain</td></tr></tbody></table>');
 const ed=new Editor({extensions:createExtensions(),content:html});
 try{
  const styles=new Map<string,any>();
  ed.state.doc.descendants(n=>{if(n.isText)styles.set(n.text!.trim(),n.marks.find(m=>m.type.name==='textStyle')?.attrs)});
  expect(styles.get('A')?.fontFamily).toContain('Arial');
  expect(styles.get('A')?.fontSize).toBe('20px');
  expect(styles.get('A')?.color).toMatch(/^(red|rgb\(255,\s*0,\s*0\))$/);
  expect(styles.get('B')?.color).toMatch(/^(blue|rgb\(0,\s*0,\s*255\))$/);
  expect(styles.get('B')?.fontSize).toBe('20px');
  expect(styles.get('Plain')).toBeUndefined();
 }finally{ed.destroy();}
});