import { it, expect, vi } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { openTemplates } from '../src/writer/extras';
import { dataUriToBytes } from '../src/io/util';
import { sparkValues } from '../src/sheets/rules';
import { printTable } from '../src/sheets/printTable';
import { newSheet, setCell } from '../src/sheets/model';

const key='obp.tpls.v1';
const a={name:'A',html:'<p>A</p>',at:1}, b={name:'B',html:'<p>B</p>',at:2};

it('P04-039 template list tolerates invalid stored JSON shape and malformed entries',()=>{
  const root=document.createElement('div'), editor=new Editor({extensions:createExtensions(),content:'<p>Dokument</p>'});
  try {
    localStorage.setItem(key,'null');
    openTemplates(root,editor);
    expect(root.querySelectorAll('[data-use]')).toHaveLength(0);
    root.replaceChildren();
    localStorage.setItem(key,JSON.stringify([null,{}, {name:42,html:'x',at:1},a]));
    openTemplates(root,editor);
    expect(root.querySelectorAll('[data-use]')).toHaveLength(1);
    expect(root.querySelector('.tpl-row')?.textContent).toContain('A');
  } finally { editor.destroy(); localStorage.removeItem(key); }
});
it('P04-040 deleting or using a displayed template cannot act on a different reordered entry',()=>{
  const root=document.createElement('div'), editor=new Editor({extensions:createExtensions(),content:'<p>Dokument</p>'});
  try {
    localStorage.setItem(key,JSON.stringify([a,b]));
    openTemplates(root,editor);
    localStorage.setItem(key,JSON.stringify([b,a]));
    root.querySelector<HTMLButtonElement>('[data-del="0"]')!.click();
    expect(JSON.parse(localStorage.getItem(key)!)).toEqual([b]);
    localStorage.setItem(key,JSON.stringify([a]));
    root.querySelector<HTMLButtonElement>('[data-use="0"]')!.click();
    expect(root.querySelector('.toast')?.textContent).toContain('Lista wzorów się zmieniła');
    expect(root.querySelector('.tpl-row')?.textContent).toContain('A');
  } finally { editor.destroy(); localStorage.removeItem(key); }
});
it('P04-041 accepts case-insensitive data scheme, MIME and base64 marker without changing bytes',()=>{
  const image=dataUriToBytes('DATA:IMAGE/PNG;BASE64,AAH/');
  expect(image?.mime).toBe('image/png'); expect(Array.from(image!.bytes)).toEqual([0,1,255]);
  expect(Array.from(dataUriToBytes('data:IMAGE/SVG+XML,%3Csvg%3E')!.bytes)).toEqual([60,115,118,103,62]);
  expect(dataUriToBytes('DATA:IMAGE/PNG;BASE64,!')).toBeNull();
});
it('P04-042 spark sources are bounded and both empty and trailing samples preserve positions',()=>{
  const read=vi.fn((r:number,c:number)=>c===0?10:c===2?20:null);
  expect(sparkValues({r1:0,c1:0,r2:0,c2:3},read)).toEqual([10,null,20,null]);
  read.mockClear();
  expect(sparkValues({r1:0,c1:0,r2:100000,c2:199},read)).toEqual([]);
  expect(sparkValues({r1:-1,c1:0,r2:1,c2:1},read)).toEqual([]);
  expect(read).not.toHaveBeenCalled();
  const sh=newSheet('S');setCell(sh,0,0,{v:10});setCell(sh,0,2,{v:20});
  sh.spark=[{r1:0,r2:0,c1:1,c2:1,src:{r1:0,r2:0,c1:0,c2:3},type:'line',color:'#123456'}];
  const html=printTable(sh,(r,c)=>sh.cells[r+','+c]?.v??null);
  expect(html).toContain('background-image:');
  sh.spark[0].src={r1:0,r2:100000,c1:0,c2:199};
  expect(printTable(sh,(r,c)=>sh.cells[r+','+c]?.v??null)).not.toContain('background-image:');
});
