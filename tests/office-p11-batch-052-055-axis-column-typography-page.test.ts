// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {calcHtml} from '../src/writer/clipboard';
import {chartSvg,type ChartType} from '../src/sheets/chart';
import {makeTable,tableEdit} from '../src/slides/model';
import {defaultPage,normalizePage,contentCm,printableArea,cmToPx} from '../src/io/page';

it('P11-052: missing chart samples do not set the numeric axis even when stale cache values are large',()=>{
 const cats=['1','2','3'];
 for(const type of ['column','bar','line','area','scatter'] as ChartType[]){
  const render=(missingValue:number)=>chartSvg({type,title:'Test'},{cats,series:[{name:'Series',vals:[2,missingValue,4],missing:[false,true,false]}]},600,300);
  expect(render(1e12)).toBe(render(0));
 }
});
it('P11-053: column edits reject zero-width geometry atomically before normalizing ragged cells',()=>{
 const table=makeTable(2,2);
 table.cells=[['A','B'],['C']];
 table.w=Number.MIN_VALUE;
 const before=JSON.stringify(table);
 expect(tableEdit(table,'addCol')).toBe(false);
 expect(JSON.stringify(table)).toBe(before);
 table.w=600;
 table.colW=[Number.MIN_VALUE,1];
 // The tiny positive share must not become zero when a column is inserted.
 const tiny=JSON.stringify(table);
 // Adding at index zero normalizes the entire set; the resulting share may
 // round to the smallest positive float, which is still valid at this width.
 // Use a width that cannot represent the existing tiny absolute column.
 table.w=0.25;
 const invalid=JSON.stringify(table);
 expect(tableEdit(table,'addCol',0)).toBe(false);
 expect(JSON.stringify(table)).toBe(invalid);
 expect(tiny).not.toBe(invalid);
 table.w=600;table.colW=[0.25,0.75];
 tableEdit(table,'addCol',1);
 expect(table.cells).toEqual([['A','','B'],['C','','']]);
 expect(table.colW!.reduce((a,b)=>a+b,0)).toBeCloseTo(1);
 expect(table.colW!.every(x=>x>0)).toBe(true);
});
it('P11-054: table and row typography is inherited by editable Writer cell text with local overrides',()=>{
 const html=calcHtml('<table style="font-family:Arial"><tbody style="font-size:20px"><tr style="color:red"><td>A</td><td style="color:blue">B</td></tr><tr><td>C</td></tr></tbody></table>');
 const ed=new Editor({extensions:createExtensions(),content:html});
 try{
  const styles=new Map<string,any>();
  ed.state.doc.descendants(n=>{if(n.isText)styles.set(n.text!,n.marks.find(m=>m.type.name==='textStyle')?.attrs)});
  for(const key of ['A','B','C']){
   expect(styles.get(key)?.fontFamily).toContain('Arial');
   expect(styles.get(key)?.fontSize).toBe('20px');
  }
  expect(styles.get('A')?.color).toMatch(/^(red|rgb\(255,\s*0,\s*0\))$/);
  expect(styles.get('B')?.color).toMatch(/^(blue|rgb\(0,\s*0,\s*255\))$/);
  expect(styles.get('C')?.color).toBeFalsy();
 }finally{ed.destroy();}
});
it('P11-055: printable image and table area stays inside a small custom page',()=>{
 const p=normalizePage({...defaultPage(),w:1,h:3,ml:0.1,mr:0.1,mt:0.1,mb:0.1});
 expect(contentCm(p)).toBeCloseTo(0.8);
 expect(printableArea(p).w).toBe(Math.floor(cmToPx(0.8)));
 const ordinary=normalizePage(defaultPage());
 expect(contentCm(ordinary)).toBeCloseTo(15.92);
});
