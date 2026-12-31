import {it,expect} from 'vitest';
import {blankSlide,newDeck,NUM_FIELD,safeObjectName} from '../src/slides/model';
import {findSlideMatches,replaceSlideMatches} from '../src/slides/search';
import {mountPivotConfigurator} from '../src/sheets/pivotConfig';
import {paragraphsToTable} from '../src/writer/tableOperationsModel';
import {mergeDocument} from '../src/writer/mailmerge';
import type {PMNode} from '../src/io/util';

it('P18-029: replacing a fragment or deleting text cannot synthesize a protected slide number field',()=>{
 const d=newDeck();
 const p={runs:[{t:'‹x› ‹#x› '+NUM_FIELD+' ok'}]};
 d.slides=[{...blankSlide(),els:[{id:'one',type:'text',x:0,y:0,w:100,h:50,paras:[p]}]}];
 const before=JSON.stringify(d);
 expect(replaceSlideMatches(d,findSlideMatches(d,'x','text').hits,'#')).toBeNull();
 expect(JSON.stringify(d)).toBe(before);
 expect(replaceSlideMatches(d,findSlideMatches(d,'x','text').hits,'')).toBeNull();
 expect(JSON.stringify(d)).toBe(before);
 expect(replaceSlideMatches(d,findSlideMatches(d,'ok','text').hits,'yes')).toBe(1);
 expect(p.runs.map(r=>r.t).join('')).toContain(NUM_FIELD+' yes');
});
it('P18-030: removing focused pivot fields and filters restores keyboard focus to a neighbor or Add',()=>{
 const host=document.body.appendChild(document.createElement('div'));
 try{
 const ui=mountPivotConfigurator(host,[['A','B','C'],[1,2,3]]);
 const btn=(aria:string)=>host.querySelector<HTMLButtonElement>('button[aria-label="'+aria+'"]')!;
 btn('Dodaj pole Wiersze').click();
 const remove=btn('Usuń pole Wiersze');remove.focus();remove.click();
 expect(ui.getSpec().rows).toHaveLength(1);
 expect(document.activeElement).toBe(host.querySelector('select[aria-label="Pole Wiersze"]'));
 const last=btn('Usuń pole Wiersze');last.focus();last.click();
 expect(document.activeElement).toBe(btn('Dodaj pole Wiersze'));
 btn('Dodaj filtr').click();const filter=btn('Usuń filtr');filter.focus();filter.click();
 expect(document.activeElement).toBe(btn('Dodaj filtr'));
 }finally{host.remove();}
});
it('P18-031: conversion cannot delete a structural separator carrying a bookmark or revision or comment',()=>{
 for(const type of ['bookmark','comment','insertion','deletion']){
 const p:PMNode={type:'paragraph',content:[{type:'text',text:'A'},{type:'text',text:';',marks:[{type,attrs:{name:'ref',id:'1'}}]},{type:'text',text:'B'}]};
 const before=JSON.stringify(p);
 expect(paragraphsToTable([p],';')).toBeNull();
 expect(JSON.stringify(p)).toBe(before);
 }
 expect(paragraphsToTable([{type:'paragraph',content:[{type:'text',text:'A;B',marks:[{type:'bold'}]}]}],';')).not.toBeNull();
});
it('P18-032: empty mail merge fields cannot silently erase reference/comment identities',()=>{
 for(const mark of [{type:'bookmark',attrs:{name:'ref'}},{type:'comment',attrs:{id:'1'}}]){
 const doc={type:'doc',content:[{type:'paragraph',content:[{type:'mergeField',attrs:{name:'A'},marks:[mark]}]}]};
 const before=JSON.stringify(doc);
 expect(()=>mergeDocument(doc,[{A:''}])).toThrow(/Puste pole/);
 expect(JSON.stringify(doc)).toBe(before);
 expect(mergeDocument(doc,[{A:'tekst'}]).content![0].content![0].marks).toEqual([mark]);
 }
 const plain={type:'doc',content:[{type:'paragraph',content:[{type:'mergeField',attrs:{name:'A'}}]}]};
 expect(mergeDocument(plain,[{A:''}]).content![0].content).toEqual([]);
});
it('P18-033: direct slide object names reject invalid XML Unicode without rejecting complete emoji',()=>{
 expect(safeObjectName('obiekt\uD800')).toBeUndefined();
 expect(safeObjectName('obiekt\uDC00')).toBeUndefined();
 expect(safeObjectName('obiekt\uFFFE')).toBeUndefined();
 expect(safeObjectName('obiekt\uFFFF')).toBeUndefined();
 expect(safeObjectName('  obiekt 😀  ')).toBe('obiekt 😀');
});
