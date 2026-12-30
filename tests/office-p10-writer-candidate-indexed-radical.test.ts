import {it,expect} from 'vitest';
import {parseEq,eqHtml,eqPlain,ommlToLinear} from '../src/writer/equation';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
it('preserves the root degree in the equation editor and native DOCX OMML',async()=>{
 expect(parseEq('root(3;x)')).toEqual({k:'seq',c:[{k:'rad',degree:[{k:'t',s:'3'}],c:[{k:'t',s:'x'}]}]});
 expect(eqHtml(parseEq('root(n;x)'))).toContain('eq-degree');
 expect(eqPlain('root(3;x)')).toBe('root(3;x)');
 expect(eqPlain('root(3;x')).toBe('root(3;x');
 const xml='<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg><m:r><m:t>5</m:t></m:r></m:deg><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad></m:oMath>';
 expect(ommlToLinear(new DOMParser().parseFromString(xml,'application/xml').documentElement)).toBe('sqrt(x)');
 const json={type:'doc',content:[{type:'paragraph',content:[{type:'equation',attrs:{src:'root(3;x)'}}]}]};
 const imported=await importDocx(await exportDocx(json,'X'));
 expect(imported.html).toContain('data-eq="root(3;x)"');
});