// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {dataUriToBytes,imageSize} from '../src/io/util';
import {tableClipboardText} from '../src/writer/clipboard';
import {Schema,Slice,Fragment} from '@tiptap/pm/model';
import {tableNodes} from '@tiptap/pm/tables';
import {parseSeparated} from '../src/io/delimited';

it('P11-056: percent-escaped base64 data URL image payloads decode once without losing bytes',()=>{
 const bytes=[251,255,255,0];
 expect(Array.from(dataUriToBytes('data:image/png;base64,%2B%2F%2F%2FAA%3D%3D')!.bytes)).toEqual(bytes);
 expect(dataUriToBytes('data:image/png;base64,%ZZ')).toBeNull();
 expect(dataUriToBytes('data:image/png;base64,%252B%2F%2F%2FAA%3D%3D')).toBeNull();
 expect(dataUriToBytes('data:image/png;base64,+///AA==')!.bytes).toEqual(Uint8Array.from(bytes));
});
it('P11-057: JPEG frame dimensions require the declared component descriptors',()=>{
 const valid=Uint8Array.from([255,216,255,192,0,11,8,0,20,0,30,1,1,17,0,255,217]);
 expect(imageSize(valid)).toEqual({w:30,h:20});
 const inconsistent=valid.slice();inconsistent[11]=3;
 expect(imageSize(inconsistent)).toBeNull();
 const zero=Uint8Array.from([255,216,255,192,0,8,8,0,20,0,30,0,255,217]);
 expect(imageSize(zero)).toBeNull();
 const truncated=Uint8Array.from([255,216,255,192,0,8,8,0,20,0,30,1,255,217]);
 expect(imageSize(truncated)).toBeNull();
});
it('P11-058: multi-row single-column clipboard preserves trailing empty rows, even covered by a merge',()=>{
 const schema=new Schema({nodes:{doc:{content:'block+'},paragraph:{group:'block',content:'text*'},text:{group:'inline'},...tableNodes({tableGroup:'block',cellContent:'paragraph+',cellAttributes:{}})}});
 const cell=(s:string,attrs?:Record<string,unknown>)=>schema.nodes.table_cell.create(attrs,[schema.nodes.paragraph.create(null,s?schema.text(s):null)]);
 const row=(cells:ReturnType<typeof cell>[])=>schema.nodes.table_row.create(null,cells);
 const t=(rows:ReturnType<typeof row>[])=>schema.nodes.table.create(null,rows);
 const round=(table:ReturnType<typeof t>)=>parseSeparated(tableClipboardText(new Slice(Fragment.from(table),0,0)),'\t');
 expect(round(t([row([cell('A')]),row([cell('')]),row([cell('')])]))).toEqual([['A'],[''],['']]);
 expect(round(t([row([cell('A',{rowspan:2})]),row([])]))).toEqual([['A'],['']]);
 expect(round(t([row([cell('')])]))).toEqual([['']]);
});
