import {expect,it} from 'vitest';
import {renameRefs} from '../src/sheets/xlsx-foreign';

it('renames multiple formula sheet references in retained chart parts, decoding XML entities safely',()=>{
 const xml='<c:f>\'Sales &amp; &lt;Q&gt;\'!$A$1+Q1!B2+q1!C3+&quot;Q1!D4&quot;</c:f>';
 const renames=new Map([['Sales & <Q>',"O'Brien & Q"],['Q1','New.Q1']]);
 expect(renameRefs(xml,renames)).toBe('<c:f>\'O\'\'Brien &amp; Q\'!$A$1+\'New.Q1\'!B2+\'New.Q1\'!C3+&quot;Q1!D4&quot;</c:f>');
 expect(renameRefs('<cx:f>&#39;Sales &amp; &lt;Q&gt;&#39;!$A$1</cx:f>',renames))
   .toBe("<cx:f>'O''Brien &amp; Q'!$A$1</cx:f>");
 expect(renameRefs('<f>Q1!A1+New.Q1!A1</f>',new Map([['Q1','New.Q1'],['New.Q1','Final']])))
   .toBe("<f>'New.Q1'!A1+'Final'!A1</f>");
 const external='<f>[Book]Q1!A1+\'[Book]Q1\'!A1+&quot;Q1!A1&quot;</f><c:foo>Q1!A1</c:foo>';
 expect(renameRefs(external,renames)).toBe(external);
});
