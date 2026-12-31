import {it,expect} from 'vitest';
import {paragraphsToTable,tableToParagraphs,simpleGrid} from '../src/writer/tableOperationsModel';
import type {PMNode} from '../src/io/util';
const para=(text:string,attrs?:PMNode['attrs']):PMNode=>({type:'paragraph',attrs,content:[{type:'text',text}]});
const table=(a:PMNode,b:PMNode):PMNode=>({type:'table',content:[{type:'tableRow',content:[{type:'tableCell',content:[a]},{type:'tableCell',content:[b]}]}]});
it('P18-006: preflight checks column and total budgets before splitting a paragraph',()=>{
 const exact=para('x'+'\t'.repeat(99));
 expect(simpleGrid(paragraphsToTable([exact])!)![0]).toHaveLength(100);
 expect(paragraphsToTable([para('x'+'\t'.repeat(100))])).toBeNull();
 expect(paragraphsToTable([para('x'+'\t'.repeat(100000))])).toBeNull();
 expect(paragraphsToTable(Array(101).fill(exact))).toBeNull();
 expect(paragraphsToTable([para('a\tb'),para('a\tb\tc')])).toBeNull();
 const split:PMNode={type:'paragraph',content:[{type:'text',text:'a\t',marks:[{type:'bold'}]},{type:'text',text:'b\tc'}]};
 expect(simpleGrid(paragraphsToTable([split])!)![0]).toHaveLength(3);
});
it('P18-007: conversion refuses distinct paragraph layouts, preserves matching ones and inline marks',()=>{
 const source=table(para('a',{textAlign:'left'}),para('b',{textAlign:'right'}));
 const original=JSON.stringify(source);expect(tableToParagraphs(source)).toBeNull();expect(JSON.stringify(source)).toBe(original);
 const a=para('a',{textAlign:'center',indentLeft:42}),b=para('b',{indentLeft:42,textAlign:'center'});
 b.content![0].marks=[{type:'bold'}];
 const out=tableToParagraphs(table(a,b))!;
 expect(out[0].attrs).toEqual(a.attrs);expect(out[0].content![2].marks).toEqual([{type:'bold'}]);
});