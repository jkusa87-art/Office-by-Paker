import { Extension, Mark, type Editor } from '@tiptap/core';
import { CHAR_KEYS, characterHtml, characterProps, safeUnderline, safeUnderlineInk, underlineHtml, safeSpacing, safeScale, safeLanguage, safeKerning, safeEmphasis, safeCaps } from '../io/writer-run';
import { dialog, toast } from '../ui';

// Keep ordinary underline and strike commands active; the variants are attributes
// of those marks, not an overlapping decoration that would survive their removal.
export const DecorationVariants=Extension.create({
  name:'decorationVariants',
  addGlobalAttributes(){return [
    {types:['underline'],attributes:{
      kind:{default:null,parseHTML:(el:HTMLElement)=>safeUnderline(el.getAttribute('data-paker-underline'))??null,renderHTML:(attrs:Record<string,unknown>)=>underlineHtml(attrs.kind,null)},
      ink:{default:null,parseHTML:(el:HTMLElement)=>safeUnderlineInk(el.getAttribute('data-paker-underline-color'))??null,renderHTML:(attrs:Record<string,unknown>)=>underlineHtml(null,attrs.ink)},
    }},
    {types:['strike'],attributes:{double:{default:null,parseHTML:(el:HTMLElement)=>el.getAttribute('data-paker-double-strike')==='1'?true:null,renderHTML:(attrs:Record<string,unknown>)=>attrs.double===true?{'data-paker-double-strike':'1',style:'text-decoration-style:double'}:{}}}},
  ];},
});
export const CharacterFormat=Mark.create({
  name:'characterFormat',
  addAttributes(){return Object.fromEntries(CHAR_KEYS.map(key=>[key,{default:null,rendered:false}]));},
  parseHTML(){return [{tag:'span[data-paker-char]',getAttrs:(el:HTMLElement)=>characterProps(Object.fromEntries(CHAR_KEYS.map(key=>[key,el.getAttribute(`data-paker-char-${key}`)])))}];},
  renderHTML({mark}){return ['span',characterHtml(mark.attrs),0];},
});

/** Apply only explicitly supplied values to a text selection. A blank field
 * is a no-op even for mixed runs; use "domyślny" to clear the named attribute.
 * Validate the entire input before changing the transaction. */
export async function editCharacterFormat(editor:Editor,root:HTMLElement,alive:()=>boolean=()=>root.isConnected){
  const state=editor.state,selection=state.selection;
  const result=await dialog(root,'Format znaków',[
    {label:'Podkreślenie (single/double/dotted/dash/wave/brak; puste = bez zmian)',value:''},
    {label:'Kolor podkreślenia (#RRGGBB, domyślny; puste = bez zmian)',value:''},
    {label:'Przekreślenie (pojedyncze/podwójne/brak; puste = bez zmian)',value:''},
    {label:'Wygląd liter (wielkie/kapitaliki/domyślny; puste = bez zmian)',value:''},
    {label:'Odstęp znaków (pt; domyślny; puste = bez zmian)',value:''},
    {label:'Język (np. pl-PL; domyślny; puste = bez zmian)',value:''},
    {label:'Znaki emfazy (dot/comma/circle/underDot/domyślny; puste = bez zmian)',value:''},
    {label:'Skala znaków (%; domyślny; puste = bez zmian)',value:''},
    {label:'Kerning (minimalny rozmiar w pt, wyłączony, domyślny; puste = bez zmian)',value:''},
  ]);
  if(!result||!alive()||editor.isDestroyed||!editor.isEditable||editor.state.doc!==state.doc||!editor.state.selection.eq(selection))return;
  const [ul,ink,strike,caps,spacing,language,emphasis,scale,kerning]=result.map(v=>(v??'').trim());
  const reset=(v:string)=>v.toLowerCase()==='domyślny';
  const patch:Record<string,unknown>={};
  const k=ul==='brak'?null:safeUnderline(ul);
  const color=reset(ink)?null:safeUnderlineInk(ink);
  const str=strike==='brak'?null:strike==='podwójne'?true:strike==='pojedyncze'?false:undefined;
  const pairs=[['caps',caps,(v:string)=>safeCaps(v==='wielkie'?'all':v==='kapitaliki'?'small':v)],['spacing',spacing,(v:string)=>safeSpacing(v.replace(',','.'))],['language',language,safeLanguage],['emphasis',emphasis,safeEmphasis],['scale',scale,(v:string)=>safeScale(v.replace(',','.'))],['kerning',kerning,(v:string)=>safeKerning(v==='wyłączony'?'off':v.replace(',','.'))]] as Array<[string,string,(v:string)=>unknown]>;
  let invalid=!!(ul&&ul!=='brak'&&!k||ink&&!reset(ink)&&!color||strike&&str===undefined||ul==='brak'&&ink&&!reset(ink));
  for(const [key,value,parse] of pairs){if(!value)continue;const v=reset(value)?null:parse(value);if(v===undefined){invalid=true;break;}patch[key]=v;}
  if(invalid){toast(root,'Nieprawidłowy format znaków. Nie zmieniono zaznaczenia.');return;}
  const chain=editor.chain();
  if(ul==='brak')chain.unsetMark('underline');
  else if(ul||ink){const fields:Record<string,unknown>={};if(ul)fields.kind=k==='single'?null:k;if(ink)fields.ink=color;chain.setMark('underline',fields);}
  if(strike==='brak')chain.unsetMark('strike');else if(strike)chain.setMark('strike',{double:str||null});
  if(Object.keys(patch).length)chain.setMark('characterFormat',patch);
  chain.run();editor.view.focus();
}
