import {it,expect} from 'vitest';
import {colorToHex} from '../src/io/util';
import {opaqueCssColor} from '../src/writer/css-color';
it('P19-081 supports absolute HSL CSS colors and does not convert transparent fills to opaque ones',()=>{
 expect(colorToHex('hsl(0, 100%, 50%)')).toBe('FF0000');
 expect(colorToHex('hsl(.5turn 100% 50%)')).toBe('00FFFF');
 expect(colorToHex('hsl(-120deg 100% 50%)')).toBe('0000FF');
 expect(opaqueCssColor('hsla(120,100%,50%,1)')).toBe('00FF00');
 expect(opaqueCssColor('hsl(120 100% 50% / 25%)')).toBeNull();
 expect(opaqueCssColor('hsl(0 100% 50% / bogus)')).toBeNull();
 expect(colorToHex('hsl(0, 100, 50)')).toBeNull();
 expect(colorToHex('hsl(from red h s l)')).toBeNull();
});
