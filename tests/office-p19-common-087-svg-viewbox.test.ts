import {it,expect} from 'vitest';
import {imageSize} from '../src/io/util';
it('P19-087 SVG viewBox accepts XML whitespace and rejects invalid repeated commas and hexadecimal numbers',()=>{
 const svg=(attrs:string)=>new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" '+attrs+'/>');
 expect(imageSize(svg('viewBox="0&#x9;0, 4e2&#xA;2e2"'))).toEqual({w:400,h:200});
 expect(imageSize(svg('width="100" viewBox="0,0,4,2"'))).toEqual({w:100,h:50});
 expect(imageSize(svg('viewBox="0,,0,400,200"'))).toBeNull();
 expect(imageSize(svg('viewBox="0 0 0x100 128"'))).toBeNull();
});
