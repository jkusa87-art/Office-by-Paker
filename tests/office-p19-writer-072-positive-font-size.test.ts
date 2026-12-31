import {it,expect} from 'vitest';
import {sizeToPt} from '../src/io/util';
it('P19-072 CSS pixel sizes that round to zero never return a zero font size',()=>{
 expect(sizeToPt('0.001px')).toBeNull();
 expect(sizeToPt('0.01px')).toBe(0.01);
 expect(sizeToPt('16px')).toBe(12);
 expect(sizeToPt('0px')).toBeNull();
});
