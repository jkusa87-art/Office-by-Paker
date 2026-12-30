// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {newSheet,type Style} from '../src/sheets/model';
import {printTable} from '../src/sheets/printTable';
import {dataUriToBytes} from '../src/io/util';
import {calcHtml,tableClipboardText} from '../src/writer/clipboard';
import {Schema,Slice,Fragment} from '@tiptap/pm/model';
import {tableNodes} from '@tiptap/pm/tables';
import {parseSeparated} from '../src/io/delimited';

it('P11-043: print only supported CSS formatting, never arbitrary recovered style declarations',()=>{
 const sh=newSheet('Print');
 sh.cells['0,0']={v:2,s:{bg:'red',color:'white',bd:'b',bc:'#123456',size:14}};
 sh.cells['0,1']={v:3,s:{bg:'invalid;outline:1px solid red',color:'invalid;opacity:0',bc:'invalid;display:none',bd:'b',align:'invalid;display:none',va:'invalid;display:none',size:'14;display:none'} as unknown as Style};
 const html=printTable(sh,(r,c)=>sh.cells[r+','+c].v!);
 expect(html).toContain('background:red');expect(html).toContain('color:white');
 expect(html).toContain('border-bottom:1px solid #123456');expect(html).toContain('font-size:14pt');
 expect(html).not.toContain('outline:');expect(html).not.toContain('opacity:');expect(html).not.toContain('display:none');
 expect(html).toContain('border-bottom:1px solid #111');
});
it('P11-044: print an embedded non-base64 SVG with charset as an image, but reject malformed or external sources',()=>{
 const sh=newSheet('SVG');
 const svg='<svg xmlns="http://www.w3.org/2000/svg"><text>Łódź</text></svg>';
 const image={src:'data:image/svg+xml;charset=utf-8,'+encodeURIComponent(svg),r:0,c:0,dx:1,dy:2,w:100,h:50};
 sh.images=[image,{...image,src:'data:image/svg+xml;charset=utf-8,%ZZ'},{...image,src:'https://example.invalid/logo.svg'}];
 const container=document.createElement('div');container.innerHTML=printTable(sh,()=>null);
 const imgs=container.querySelectorAll('img');expect(imgs).toHaveLength(1);
 const result=dataUriToBytes(imgs[0].getAttribute('src')!)!;
 expect(new TextDecoder().decode(result.bytes)).toBe(svg);
});
it('P11-045: explicit CSS on a legacy FONT in a pasted table wins over presentational attributes',()=>{
 const root=document.createElement('div');
 root.innerHTML=calcHtml('<table><tr><td><font face="Arial" size="7" color="red" style="color:blue;font-size:12pt;font-family:Calibri">Text</font></td></tr></table>');
 const spans=[...root.querySelectorAll<HTMLElement>('font span')];
 expect(spans.length).toBeGreaterThan(0);
 expect(spans.every(s=>s.style.color==='blue'||s.style.color==='rgb(0, 0, 255)')).toBe(true);
 expect(spans.every(s=>s.style.fontSize==='12pt'&&s.style.fontFamily==='Calibri')).toBe(true);
});
it('P11-046: a selected blank table cell serializes as an explicit empty TSV field',()=>{
 const schema=new Schema({nodes:{doc:{content:'block+'},paragraph:{group:'block',content:'text*'},text:{group:'inline'},...tableNodes({tableGroup:'block',cellContent:'paragraph+',cellAttributes:{}})}});
 const row=schema.nodes.table_row.create(null,[schema.nodes.table_cell.create(null,[schema.nodes.paragraph.create()])]);
 const table=schema.nodes.table.create(null,[row]);
 const text=tableClipboardText(new Slice(Fragment.from(table),0,0));
 expect(text).toBe('""');expect(parseSeparated(text,'\t')).toEqual([['']]);
});
