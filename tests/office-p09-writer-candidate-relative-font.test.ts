import {it,expect} from 'vitest';
import {calcHtml} from '../src/writer/clipboard';
it('legacy HTML table fonts preserve relative small and large sizes',()=>{
 const html=calcHtml('<table><tbody><tr><td><font size="+2">Large</font><font size="-2">Small</font><font size="+9">Max</font><font size="-9">Min</font><font size="bad">Literal</font></td></tr></tbody></table>');
 const d=new DOMParser().parseFromString(html,'text/html');
 const spans=Array.from(d.querySelectorAll('font')).map(f=>f.querySelector('span')?.style.fontSize);
 expect(spans).toEqual(['24px','10px','48px','10px',undefined]);
});
