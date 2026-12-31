// Semicolons in quoted/escaped text or bracket tokens do not delimit sections.
export function fmtSections(code:string):string[] {
  const sections:string[]=[];let start=0,quote=false,bracket=false;
  for(let i=0;i<code.length;i++){
    const ch=code[i];
    if(!quote&&(ch==='\\'||!bracket&&(ch==='_'||ch==='*'))){i++;continue;}
    if(ch==='"'&&!bracket)quote=!quote;
    else if(!quote){
      if(ch==='[')bracket=true;else if(ch===']')bracket=false;
      else if(ch===';'&&!bracket){sections.push(code.slice(start,i));start=i+1;}
    }
  }
  sections.push(code.slice(start));return sections;
}
type TextFormatPart={text:string}|{placeholder:true};
export function textFormatParts(code:string,requirePlaceholder=true):TextFormatPart[]|undefined {
  if(fmtSections(code).length!==1)return;
  const parts:TextFormatPart[]=[];let placeholders=0,pos=0;
  const tokens=/"([^"]*)"|\\(.)|@|[^"\\@]+/g;
  for(const match of code.matchAll(tokens)){
    if(match.index!==pos)return;
    pos+=match[0].length;
    if(match[0]==='@'){parts.push({placeholder:true});placeholders++;}
    else{
      const text=match[1]??match[2]??match[0];
      // Unquoted format syntax is not a literal part of a text template.
      if(match[1]===undefined&&match[2]===undefined&&/[\p{L}\p{N}#?%_*$;\[\]]/u.test(text))return;
      parts.push({text});
    }
  }
  if(pos!==code.length||placeholders!==(requirePlaceholder?1:0))return;
  return parts;
}
