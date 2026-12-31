import {it,expect,vi} from 'vitest';
import {readData,mergeDocument} from '../src/writer/mailmerge';
import {calcHtml} from '../src/writer/clipboard';
it('P19-058 rejects partial mail merge data reads before parsing',async()=>{
 const bytes=new TextEncoder().encode('Name\nAda');
 const file=new File([bytes],'names.csv');
 Object.defineProperty(file,'arrayBuffer',{value:vi.fn(async()=>bytes.slice(0,4).buffer)});
 await expect(readData(file)).rejects.toThrow(/Niekompletny odczyt/);
 const good=new File([bytes],'names.csv');
 vi.spyOn(good,'arrayBuffer').mockResolvedValue(bytes.buffer);
 expect(await readData(good)).toEqual({fields:['Name'],rows:[{Name:'Ada'}]});
});
it('P19-060 literal text mentioning a PM attribute does not suppress imported spreadsheet style',()=>{
 const html='<table><tr><td><font color="red">data-pm-slice=literal</font></td></tr></table>';
 const out=calcHtml(html),t=document.createElement('template');t.innerHTML=out;
 expect(t.content.querySelector('span')?.style.color).toBe('red');
 expect(t.content.textContent).toBe('data-pm-slice=literal');
 const internal='<table data-pm-slice="1 1 []"><tr><td><font color="red">A</font></td></tr></table>';
 expect(calcHtml(internal)).toBe(internal);
});
it('P19-061 merged records do not share nested node or mark metadata with the source or each other',()=>{
 const doc={type:'doc',content:[{type:'paragraph',attrs:{custom:{width:10}},content:[{type:'text',text:'A',marks:[{type:'textStyle',attrs:{custom:{size:12}}}]}]}]};
 const merged=mergeDocument(doc,[{},{}]);
 const paras=merged.content!.filter(n=>n.type==='paragraph');
 paras[0].attrs!.custom.width=99;
 paras[0].content![0].marks![0].attrs!.custom.size=77;
 expect(paras[1].attrs!.custom.width).toBe(10);
 expect(paras[1].content![0].marks![0].attrs!.custom.size).toBe(12);
 expect(doc.content[0].attrs.custom.width).toBe(10);
 expect(doc.content[0].content[0].marks[0].attrs.custom.size).toBe(12);
});
