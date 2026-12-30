import { expect,it } from 'vitest';
import { chartToText,parseChartData,htmlToParas,parasToHtml } from '../src/slides/slideapp';
it('preserves chart category and series whitespace during a chart edit roundtrip',()=>{
  const ch={type:'column' as const,title:'t',cats:[' A ','B  '],series:[{name:' Sales ',vals:[2,3]}]};
  expect(parseChartData(chartToText(ch))).toEqual({cats:ch.cats,series:ch.series});
  expect(parseChartData('Category;Value\n A ; 2 ').series[0].vals).toEqual([2]);
});
it('distinguishes real zero width text from a synthetic empty run, retaining the empty run format',()=>{
  const root=document.createElement('div');document.body.appendChild(root);
  try{
    root.innerHTML=parasToHtml([{runs:[{t:'one\u200btwo',size:20}]},{runs:[{t:'',size:28,b:true,color:'#123456'}]}]);
    const back=htmlToParas(root);
    expect(back[0].runs.map(r=>r.t).join('')).toBe('one\u200btwo');
    expect(back[1].runs).toEqual([expect.objectContaining({t:'',size:28,b:true,color:'#123456'})]);
    root.querySelector('[data-paker-empty-run]')!.textContent='\u200bTyped';
    expect(htmlToParas(root)[1].runs.map(r=>r.t).join('')).toBe('Typed');
  }finally{root.remove();}
});
