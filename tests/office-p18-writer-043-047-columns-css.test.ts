import {it,expect,afterEach} from 'vitest';
import {Editor} from '@tiptap/core';
import JSZip from 'jszip';
import {createExtensions} from '../src/writer/extensions';
import {setColumns} from '../src/writer/nodes';
import {opaqueCssColor} from '../src/writer/css-color';
import {exportDocx} from '../src/io/docx-export';
import {exportOdt} from '../src/io/odt-export';
import type {PMNode} from '../src/io/util';
let ed:Editor|undefined;
afterEach(()=>{ed?.destroy();ed=undefined;document.body.replaceChildren();});
function open(content:string){ed=new Editor({element:document.body.appendChild(document.createElement('div')),extensions:createExtensions(),content});return ed;}
function blocks(e:Editor){return Array.from({length:e.state.doc.childCount},(_,i)=>e.state.doc.child(i)).filter(n=>n.type.name!=='paragraph'||n.content.size>0);}
function attrs(e:Editor,kind:string,key:string){const out:unknown[]=[];e.state.doc.descendants(n=>{if(n.type.name===kind)out.push(n.attrs[key]);});return out;}
it('P18-043: a cross-section column edit changes all selected blocks without nested column wrappers; remove columns in the same selection',()=>{
 const e=open('<div data-columns data-count="2" data-gap="1.25"><p>First</p></div><p>Second</p><div data-columns data-count="2" data-gap="2"><p>Third</p></div>');
 const paragraphPositions:number[]=[];e.state.doc.descendants((node,pos)=>{if(node.type.name==='paragraph')paragraphPositions.push(pos);});
 e.commands.setTextSelection({from:paragraphPositions[0]+1,to:paragraphPositions[2]+2});
 expect(setColumns(e,3,1)).toBe(true);
 expect(blocks(e).map(n=>n.type.name)).toEqual(['columns','columns','columns']);
 expect(blocks(e).map(n=>[n.attrs.count,n.attrs.gap,n.textContent])).toEqual([[3,1,'First'],[3,1,'Second'],[3,1,'Third']]);
 expect(blocks(e).every(n=>n.childCount===1&&n.firstChild?.type.name==='paragraph')).toBe(true);
 e.commands.selectAll();expect(setColumns(e,1)).toBe(true);expect(blocks(e).map(n=>n.type.name)).toEqual(['paragraph','paragraph','paragraph']);expect(e.state.doc.textContent).toBe('FirstSecondThird');
});
it('P18-044: top-level page breaks remain explicit and outside column sections in both native exports',async()=>{
 const e=open('<p>Before</p><div data-page-break></div><p>After</p>');e.commands.selectAll();
 expect(setColumns(e,2,1.25)).toBe(true);expect(blocks(e).map(n=>n.type.name)).toEqual(['columns','pageBreak','columns']);
 expect(blocks(e).map(n=>n.textContent)).toEqual(['Before','','After']);
 const json=e.getJSON() as PMNode;
 const wx=await (await JSZip.loadAsync(await exportDocx(json))).file('word/document.xml')!.async('string');
 const ox=await (await JSZip.loadAsync(await exportOdt(json))).file('content.xml')!.async('string');
 expect(wx).toContain('w:type="page"');expect(wx).toContain('w:num="2"');
 expect(ox).toContain('fo:break-before="page"');expect(ox).toContain('fo:column-count="2"');
 expect(wx.indexOf('Before')).toBeLessThan(wx.indexOf('w:type="page"'));expect(wx.indexOf('w:type="page"')).toBeLessThan(wx.indexOf('After'));
});
it('P18-045: transparent/translucent pasted paragraph and cell shading never becomes opaque; valid direct fills remain safe',()=>{
 const e=open('<p style="background-color:rgba(0,0,0,0)">A</p><p style="background-color:rgba(17,34,51,0.5)">B</p><p style="background-color:rgba(17,34,51,1)">C</p><table><tr><td style="background-color:rgba(10,20,30,0.4)"><p>D</p></td><td data-bg="#aabbcc"><p>E</p></td><td data-bg="red;position:fixed"><p>F</p></td></tr></table>');
 expect(attrs(e,'paragraph','pbg').slice(0,3)).toEqual([null,null,'#112233']);expect(attrs(e,'tableCell','bg')).toEqual([null,'#aabbcc',null]);
 expect(e.getHTML()).not.toContain('position:fixed');expect(opaqueCssColor('#123F')).toBe('112233');expect(opaqueCssColor('#1230')).toBeNull();
});
it('P18-046: opaque RGBA border imported as native RGB; transparent borders are not flattened',()=>{
 const e=open('<table><tr><td style="border-top:2pt solid rgba(17,34,51,1);border-left:2pt dashed rgba(17,34,51,0.25)"><p>A</p></td></tr></table>');
 expect(attrs(e,'tableCell','cellBorders')[0]).toEqual({top:{style:'single',size:16,color:'112233'}});
 expect(opaqueCssColor('rgb(17 34 51 / 100%)')).toBe('112233');expect(opaqueCssColor('rgb(17 34 51 / 25%)')).toBeNull();
});
it('P18-047: pasted paragraph direction accepts case-insensitive HTML values and valid CSS direction when dir=auto',()=>{
 const e=open('<p dir="RTL">Alpha</p><p dir="auto" style="direction:rtl">Beta</p><p dir="LTR">Gamma</p>');
 expect(attrs(e,'paragraph','direction')).toEqual(['rtl','rtl','ltr']);
 expect(e.getHTML()).toContain('dir="rtl"');
});
