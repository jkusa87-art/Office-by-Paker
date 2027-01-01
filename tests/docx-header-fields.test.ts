import { test, expect } from 'vitest';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';

const ns = 'xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const size = '<x:pgSz x:w="11906" x:h="16838"/>';
const run = (s: string) => '<x:r><x:t>' + s + '</x:t></x:r>';
const field = (code: string, value: string) => '<x:fldSimple x:instr="' + code + '">' + run(value) + '</x:fldSimple>';
async function fixture(header: string, footer: string, enabled = '1') {
  const zip = new JSZip();
  zip.file('word/document.xml', `<x:document ${ns}><x:body>
    <x:p><x:pPr><x:sectPr><x:headerReference r:id="h"/><x:footerReference x:type="even" r:id="e"/>${size}</x:sectPr></x:pPr>${run('a')}</x:p>
    <x:p>${run('b')}</x:p><x:sectPr><x:footerReference r:id="f"/>${size}</x:sectPr>
  </x:body></x:document>`);
  zip.file('word/settings.xml', `<x:settings ${ns}><x:evenAndOddHeaders x:val="${enabled}"/></x:settings>`);
  zip.file('word/_rels/document.xml.rels', '<Relationships>' + ['h','f','e'].map(id =>
    `<Relationship Id="${id}" Target="${id}.xml"/>`).join('') + '</Relationships>');
  for (const [id, text] of Object.entries({h:header, f:footer, e:run('parzysta')})) {
    const tag = id === 'h' ? 'hdr' : 'ftr';
    zip.file('word/' + id + '.xml', `<x:${tag} ${ns}><x:p>${text}</x:p></x:${tag}>`);
  }
  return (await importDocx(await zip.generateAsync({type:'uint8array'}))).page;
}

test('inherit independent references, ignore deleted fragments and preserve literal punctuation', async () => {
  const header = run('Firma') + '<x:del>' + run('stare') + '</x:del><x:r><x:br/></x:r>' + run('Dział') +
    '<x:r><x:noBreakHyphen/></x:r>' + run('B -');
  expect(await fixture(header, run('Razem ') + field('NUMPAGES','23'))).toMatchObject({
    header: 'Firma\nDział‑B -', footer: 'Razem {##}', num: 'none', diffEven: true, footerEven: 'parzysta',
  });
});

test('simple PAGE field excludes cached value but preserves other fields', async () => {
  expect(await fixture('', '<x:pPr><x:jc x:val="end"/></x:pPr>' + run('Tom 1 · ') +
    field(' page ','7') + run(' z ') + field('NUMPAGES','14'), 'off')).toMatchObject({
    footer:'Tom 1 · {#} z {##}', num:'none', footerAlign:'right', diffEven:false,
  });
});

test('split field instructions, tab content and unrelated tab stops', async () => {
  const complex = `<x:r><x:fldChar x:fldCharType="begin"/></x:r><x:r><x:instrText> PA</x:instrText></x:r>
    <x:r><x:instrText>GE \\* MERGEFORMAT</x:instrText></x:r><x:r><x:fldChar x:fldCharType="separate"/></x:r>
    ${run('42')}<x:r><x:fldChar x:fldCharType="end"/></x:r>`;
  expect(await fixture('', '<x:pPr><x:tabs><x:tab x:val="left"/></x:tabs></x:pPr>' + run('Nr') + complex))
    .toMatchObject({footer:'Nr',num:'footer-center'});
  expect(await fixture('', run('A') + '<x:r><x:tab/></x:r>' + run('B') + complex))
    .toMatchObject({footer:'A\tB{#}',num:'none'});
  expect(await fixture('', run('A') + '<x:r><x:tab/><x:br/></x:r>' + run('B') + complex))
    .toMatchObject({footer:'A\nB',num:'footer-center'});
});

test('VML watermark with alternate namespace prefix and encoded text', async () => {
  expect(await fixture('<x:r><x:pict><v2:textpath xmlns:v2="urn:schemas-microsoft-com:vml" string="A &amp; B"/></x:pict></x:r>', ''))
    .toMatchObject({watermark:'A & B'});
});
