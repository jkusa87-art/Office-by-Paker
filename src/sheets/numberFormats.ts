import { fmtSections, parseFmt, textFormatParts, fractionFormat } from './format';

export const NUMBER_FORMATS:[string,string][]=[
  ['', 'Ogólny'], ['0', 'Liczba 0'], ['0.00', 'Liczba 0,00'], ['0.000', 'Liczba 0,000'],
  ['#,##0', 'Tysiące 1 234'], ['#,##0.00', 'Tysiące 1 234,50'], ['0%', 'Procent 0%'],
  ['0.00%', 'Procent 0,00%'], ['0.00E+00', 'Notacja naukowa 1,23E+04'], ['##0.0E+0', 'Notacja inżynierska'],
  ['# ?/?', 'Ułamek 1/2'], ['# ??/??', 'Ułamek dwucyfrowy'],
  ['#,##0.00 "zł"', 'Waluta zł'], ['#,##0.00 "€"', 'Waluta €'], ['#,##0.00 "$"', 'Waluta $'],
  ['dd.mm.yyyy', 'Data'], ['yyyy-mm-dd', 'Data ISO'],
  ['dd.mm.yyyy hh:mm:ss', 'Data i czas'], ['hh:mm', 'Czas (godz:min)'], ['hh:mm:ss', 'Czas (godz:min:sek)'],
  ['h:mm AM/PM', 'Czas 12-godzinny'], ['hh:mm:ss.000', 'Czas (z milisekundami)'],
  ['[hh]:mm:ss', 'Czas trwania (godz:min:sek)'], ['[m]:ss', 'Czas trwania (min:sek)'],
  ['[s].000', 'Czas trwania (sekundy, milisekundy)'], ['@', 'Tekst'],
];

/** Accept the formats the calculation/display engine can interpret. */
export function isEditableNumberFormat(code:string):boolean{
  if(!code||code.length>160||/[\u0000-\u001f]/.test(code))return false;
  const sections=fmtSections(code);
  if(sections.length>4)return false;
  // The format engine supports two comparison sections followed by an
  // optional numeric fallback and a fourth text template. Allow entering
  // this supported subset without accepting arbitrary bracket syntax.
  const comparisons=sections.map(part=>/^\[(<=|>=|<>|<|>|=)([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\]/i.exec(part));
  const conditioned=comparisons.some(Boolean);
  if(conditioned){
    if(!comparisons[0]||comparisons.slice(2).some(Boolean)||(sections.length>2&&!comparisons[1]))return false;
    return sections.every((part,index)=>{
      if(index===3)return part===''||!!textFormatParts(part)||!!textFormatParts(part,false);
      const match=comparisons[index];
      if(match&&!Number.isFinite(Number(match[2])))return false;
      const body=match?part.slice(match[0].length):part;
      return !body||(!/@/.test(body.replace(/"[^"]*"|\\./g,''))&&(!!textFormatParts(body,false)||editableSection(body)));
    });
  }
  if(sections.length>1)return sections.every((part,index)=>{
    const plain=part.replace(/"[^"]*"|\\./g,'');
    if(/["\\;*?_]/.test(plain)||/\[(?!hh?\]|mm?\]|ss?\])/i.test(plain))return false;
    if(index===3)return !/[\p{L}\d0#%\[\]]/u.test(plain);
    if(/@/.test(plain))return false;
    return !part||(!/[\p{L}\d0#%\[\]]/u.test(plain))||editableSection(part);
  });
  return !!textFormatParts(code)||(/["\\]/.test(code)&&!!textFormatParts(code,false))||editableSection(code);
}
function editableSection(code:string):boolean{
  if(/^general$/i.test(code)||code==='@'||!!fractionFormat(code)||/^#{0,2}0(?:\.(0{1,15}))?E[+-]0{1,8}$/i.test(code))return true;
  const plain=code.replace(/"[^"]*"|\\./g,'');
  // Conditional sections and unsupported bracket tokens remain unsupported.
  if(/[";\\@]/.test(plain)||/\[(?!hh?\]|mm?\]|ss?\])/i.test(plain))return false;
  const f=parseFmt(code);
  if(f.kind==='num')return f.dec<=100&&(f.minInt??0)<=100;
  if(f.kind!=='date'||/m{6,}/i.test(plain))return false;
  const rest=plain.replace(/\[(?:hh?|mm?|ss?)\](?:[.,]0{1,3})?|yyyy|yy|m{1,5}|d{1,4}|am\/pm|a\/p|hh?|ss?(?:[.,]0{1,3})?/gi,'');
  return !/[\p{L}\d]/u.test(rest);
}
