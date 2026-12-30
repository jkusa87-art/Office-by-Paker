import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
async function read(body:string){
 const zip=new JSZip();zip.file('word/document.xml',`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${body}</w:p></w:body></w:document>`);
 const root=document.createElement('div');root.innerHTML=(await importDocx(await zip.generateAsync({type:'uint8array'}))).html;return root;
}
it('reads explicitly complex-script Word runs using cs text properties, not the Latin default',async()=>{
 const root=await read('<w:r><w:rPr><w:rtl/><w:b w:val="0"/><w:bCs/><w:iCs/><w:sz w:val="22"/><w:szCs w:val="38"/><w:rFonts w:ascii="Calibri" w:cs="Amiri"/></w:rPr><w:t>العربية</w:t></w:r><w:r><w:rPr><w:bCs/><w:szCs w:val="38"/></w:rPr><w:t>Latin</w:t></w:r>');
 const styled=root.querySelector('span')!,style=styled.getAttribute('style')!;
 expect(style).toContain('font-size:19pt');expect(style).toContain('Amiri');expect(styled.querySelector('strong em, em strong')?.textContent).toBe('العربية');
 expect(root.querySelector('p')?.lastChild?.textContent).toBe('Latin');expect(root.querySelector('p')?.lastChild?.nodeType).toBe(3);
});
it('preserves Word symbol runs and their glyph font, rejecting invalid surrogate values',async()=>{
 const root=await read('<w:r><w:t>A</w:t><w:sym w:font="Arial" w:char="03A9"/><w:sym w:font="Symbol" w:char="F0B7"/><w:sym w:font="Arial" w:char="D800"/><w:t>B</w:t></w:r>');
 expect(root.textContent).toBe('AΩ\uf0b7B');
 const symbols=Array.from(root.querySelectorAll('span'));
 expect(symbols[0].getAttribute('style')).toContain('Arial');expect(symbols[1].getAttribute('style')).toContain('Symbol');
});
