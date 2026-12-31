import {it,expect} from 'vitest';
import {firstFontFamily,quoteFontFamily,imageSize} from '../src/io/util';
it('P19-077 decodes CSS escapes in quoted font families without splitting fallback lists',()=>{
 const css='"A\\26 B\\2c C", serif';
 expect(firstFontFamily(css)).toBe('A&B,C');
 expect(firstFontFamily('"A\\000000 B"')).toBe('A�B');
 expect(firstFontFamily(quoteFontFamily('A\\B "C"'))).toBe('A\\B "C"');
 expect(firstFontFamily('"A\\\nB", serif')).toBe('AB');
});
it('P19-078 reads SVG dimensions written in scientific notation',()=>{
 const svg=(attrs:string)=>new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" '+attrs+'/>');
 expect(imageSize(svg('width="1e2" height="2.5e1"'))).toEqual({w:100,h:25});
 expect(imageSize(svg('width="1e2px" viewBox="0 0 4 2"'))).toEqual({w:100,h:50});
 expect(imageSize(svg('width="1e999" height="25"'))).toBeNull();
});
