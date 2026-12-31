import {expect,it} from 'vitest';
import {pageFormatFromOdf} from '../src/io/page';
it('P19-076 unsupported ODF page number format never resolves inherited JS properties',()=>{
 for(const bad of ['constructor','__proto__','toString','valueOf',null,{},'unknown'])expect(pageFormatFromOdf(bad)).toBe('decimal');
 expect(['I','i','A','a','1'].map(pageFormatFromOdf)).toEqual(['upperRoman','lowerRoman','upperLetter','lowerLetter','decimal']);
});
