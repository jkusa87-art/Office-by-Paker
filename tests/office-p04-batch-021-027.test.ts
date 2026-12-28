import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {bookmarkName,listBookmarks,fullText} from '../src/writer/fields';
import {tableClipboardText} from '../src/writer/clipboard';
import {formatValue,dateToSerial} from '../src/sheets/format';
import {newSheet} from '../src/sheets/model';
import {readRules,cellsToRects,writeRules,condToOds,condMatch,type CondRule} from '../src/sheets/rules';

it('P04-021 preserves Polish diacritics in decomposed Unicode bookmark names',()=>{
  expect(bookmarkName('Zażółć gęślą'.normalize('NFD'))).toBe('Zażółć_gęślą');
  expect(bookmarkName('123 _ Wstęp'.normalize('NFD'))).toBe('Wstęp');
});

it('P04-022 cross references preserve word boundaries at bookmarked manual breaks',()=>{
  const ed=new Editor({extensions:createExtensions()});
  const marks=[{type:'bookmark',attrs:{name:'Address'}}];
  try {
    ed.commands.setContent({type:'doc',content:[
      {type:'paragraph',content:[{type:'text',text:'A',marks},{type:'hardBreak',marks},{type:'text',text:'B',marks}]},
      {type:'paragraph',content:[{type:'xref',attrs:{target:'Address',text:''}}]}
    ]});
    expect(fullText(ed.state.doc.firstChild!)).toBe('A B');
    expect(listBookmarks(ed.state.doc)[0].text).toBe('A B');
    expect(ed.state.doc.lastChild!.firstChild!.attrs.text).toBe('A B');
  } finally {ed.destroy();}
});

it('P04-023 distinguishes month and minute placeholders by clock-token context',()=>{
  const v=dateToSerial(new Date(Date.UTC(2026,11,28,12,5,7)));
  expect(formatValue(v,'yyyy:mm:dd')).toBe('2026:12:28');
  expect(formatValue(v,'hh" h "mm" m "ss')).toBe('12 h 05 m 07');
  expect(formatValue(v,'mm:ss')).toBe('05:07');
  expect(formatValue(31/24+5/1440,'[hh]:mm')).toBe('31:05');
});

it('P04-024 imports a color scale for every disjoint XLSX sqref range',()=>{
  const xml='<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1:A2 C1:C2"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting></worksheet>';
  const sh=newSheet('Data');readRules(new DOMParser().parseFromString(xml,'application/xml'),null,sh);
  expect(sh.scales).toEqual([
    {r1:0,c1:0,r2:1,c2:0,colors:['#ff0000','#00ff00']},
    {r1:0,c1:2,r2:1,c2:2,colors:['#ff0000','#00ff00']}
  ]);
  expect(sh.scales![0].colors).not.toBe(sh.scales![1].colors);
});

it('P04-025 disjoint selection rectangles do not repeat duplicated cells',()=>{
  expect(cellsToRects([[0,0],[1,1],[0,0],[1,1]])).toEqual([
    {r1:0,c1:0,r2:0,c2:0},{r1:1,c1:1,r2:1,c2:1}
  ]);
  expect(cellsToRects([[0,0],[0,1],[0,0]])).toEqual([{r1:0,c1:0,r2:0,c2:1}]);
});

it('P04-026 plain table clipboard preserves visible field values and placeholders',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<table><tr><td><p><span data-seq="Rysunek">1</span></p></td><td><p><span data-merge="Name">«Name»</span></p></td></tr><tr><td><p><span data-bm="Target">Alpha</span></p></td><td><p><span data-xref="Target">Alpha</span></p></td></tr></table>'});
  try {
    ed.commands.setNodeSelection(0);
    expect(tableClipboardText(ed.state.selection.content())).toBe('1\t«Name»\nAlpha\tAlpha');
  } finally {ed.destroy();}
});

it('P04-027 exports conditional between bounds in the same order used for local evaluation',()=>{
  const rule:CondRule={r1:0,c1:0,r2:1,c2:0,op:'between',v1:'10',v2:'2,5'};
  const sh=newSheet('Data');sh.cf=[rule];
  expect(condMatch(rule,5)).toBe(true);
  expect(writeRules([sh]).sheetXml[0]).toContain('<formula>2.5</formula><formula>10</formula>');
  expect(condToOds(rule)).toBe('between(2.5,10)');
  expect(rule.v1).toBe('10');
});
