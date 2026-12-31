import type {PageNumFormat} from './page';
export type NoteKind='foot'|'end';
export type NoteRestart='continuous'|'section'|'chapter'|'page';
export type NotePosition='pageBottom'|'beneathText'|'sectEnd'|'docEnd';
export type NoteSettings={format?:PageNumFormat;start?:number;restart?:NoteRestart;position?:NotePosition;prefix?:string;suffix?:string};
const ownValue=<T>(values:Record<string,T>,key:unknown):T|undefined=>
 typeof key==='string'&&Object.prototype.hasOwnProperty.call(values,key)?values[key]:undefined;
const formats:readonly string[]=['decimal','upperRoman','lowerRoman','upperLetter','lowerLetter'];
export function safeNoteStart(v:unknown):number|undefined{
 const n=typeof v==='number'||typeof v==='string'&&/^\d+$/.test(v)?Number(v):NaN;
 return Number.isSafeInteger(n)&&n>=0&&n<=999999?n:undefined;
}
/** Plain text only; trim controls and bound XML/UI output. */
export function noteAffix(v:unknown):string|undefined{
 return typeof v==='string'?Array.from(v.replace(/[\uD800-\uDFFF]/gu,'\uFFFD').replace(/[\u0000-\u001F\u007F\uFFFE\uFFFF]/g,'')).slice(0,40).join(''):undefined;
}
export function normalizeNoteSettings(raw:unknown,kind:NoteKind):NoteSettings|undefined{
 if(!raw||typeof raw!=='object')return undefined;
 const r=raw as Record<string,unknown>,n:NoteSettings={};
 if(typeof r.format==='string'&&formats.includes(r.format))n.format=r.format as PageNumFormat;
 const start=safeNoteStart(r.start);if(start!==undefined)n.start=start;
 if(typeof r.restart==='string'&&(['continuous','section','chapter',...(kind==='foot'?['page']:[])]).includes(r.restart))n.restart=r.restart as NoteRestart;
 if(typeof r.position==='string'&&(kind==='foot'?['pageBottom','beneathText','sectEnd','docEnd']:['sectEnd','docEnd']).includes(r.position))n.position=r.position as NotePosition;
 const prefix=noteAffix(r.prefix),suffix=noteAffix(r.suffix);
 if(prefix!==undefined)n.prefix=prefix;if(suffix!==undefined)n.suffix=suffix;
 return Object.keys(n).length?n:undefined;
}
export const noteOdfFormat=(f:unknown):string|undefined=>ownValue({decimal:'1',upperRoman:'I',lowerRoman:'i',upperLetter:'A',lowerLetter:'a'} as Record<string,string>,f);
export const noteFormatFromOdf=(f:unknown):PageNumFormat|undefined=>ownValue({'1':'decimal',I:'upperRoman',i:'lowerRoman',A:'upperLetter',a:'lowerLetter'} as Record<string,PageNumFormat>,f);
export function wordNoteProperties(raw:unknown,kind:NoteKind):string{
 const n=normalizeNoteSettings(raw,kind);if(!n)return '';
 // Word's footnote position enumeration has no docEnd; preserve that ODT-only
 // option in memory, but do not write an invalid Word position.
 const pos=n.position&&(kind!=='foot'||n.position!=='docEnd')?'<w:pos w:val="'+n.position+'"/>':'';
 const fmt=n.format?'<w:numFmt w:val="'+n.format+'"/>':'';
 const start=n.start!==undefined?'<w:numStart w:val="'+n.start+'"/>':'';
 const restart=n.restart&&n.restart!=='chapter'?'<w:numRestart w:val="'+({continuous:'continuous',section:'eachSect',page:'eachPage'} as const)[n.restart]+'"/>':'';
 return pos+fmt+start+restart;
}
export function wordNoteXml(raw:unknown,kind:NoteKind):string{
 const children=wordNoteProperties(raw,kind);
 return children?'<w:'+(kind==='foot'?'footnote':'endnote')+'Pr>'+children+'</w:'+(kind==='foot'?'footnote':'endnote')+'Pr>':'';
}
export const noteRestartFromWord=(v:unknown):NoteRestart|undefined=>ownValue({continuous:'continuous',eachSect:'section',eachPage:'page'} as Record<string,NoteRestart>,v);
export const noteRestartFromOdf=(v:unknown):NoteRestart|undefined=>ownValue({document:'continuous',chapter:'chapter',page:'page'} as Record<string,NoteRestart>,v);
export const notePositionFromOdf=(v:unknown):NotePosition|undefined=>ownValue({page:'pageBottom',text:'beneathText',section:'sectEnd',document:'docEnd'} as Record<string,NotePosition>,v);
function attr(v:string):string{return v.replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
export function odfNoteXml(raw:unknown,kind:NoteKind):string{
 const n=normalizeNoteSettings(raw,kind);if(!n)return '';
 const props:string[]=[];
 if(n.format){props.push('style:num-format="'+noteOdfFormat(n.format)+'"');if(n.format.endsWith('Letter'))props.push('style:num-letter-sync="false"');}
 if(n.start!==undefined)props.push('text:start-value="'+n.start+'"');
 if(n.restart&&n.restart!=='section')props.push('text:start-numbering-at="'+({continuous:'document',chapter:'chapter',page:'page'} as const)[n.restart]+'"');
 if(kind==='foot'&&n.position)props.push('text:footnotes-position="'+({pageBottom:'page',beneathText:'text',sectEnd:'section',docEnd:'document'} as const)[n.position]+'"');
 if(n.prefix!==undefined)props.push('style:num-prefix="'+attr(n.prefix)+'"');
 if(n.suffix!==undefined)props.push('style:num-suffix="'+attr(n.suffix)+'"');
 return props.length?'<text:notes-configuration text:note-class="'+(kind==='foot'?'footnote':'endnote')+'" '+props.join(' ')+'/>':'';
}
