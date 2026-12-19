import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { writeFileSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { defaultPage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAoAAAAKCAYAAACNMs+9AAAAFUlEQVR42mP8z8BQz0AEYBxVSF+FABJADveWkH6oAAAAAElFTkSuQmCC';
const lorem = 'Lorem ipsum dolor sit amet consectetur. '.repeat(40);
const imgs = (ed: Editor) => { const o: any[] = []; ed.state.doc.descendants((n) => { if (n.type.name === 'image') o.push({ wrap: n.attrs.wrap, w: n.attrs.width }); }); return o; };
describe('obtaczanie obrazów', () => {
  for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    it(`${fmt}: zapis i odczyt`, async () => {
      const ed = new Editor({ extensions: createExtensions(), content: `<p><img src="${PNG}" width="120" height="120" data-wrap="right">${lorem}</p><p><img src="${PNG}" width="80" height="80" data-wrap="left">${lorem}</p><p><img src="${PNG}" width="50" height="50">tekst</p>` });
      expect(imgs(ed).map((i) => i.wrap)).toEqual(['right', 'left', null]);
      const bytes = await exp(ed.getJSON() as any, 'T', defaultPage());
      writeFileSync(`/tmp/w/wrap.${fmt}`, bytes);
      const back: any = await imp(bytes as any);
      const ed2 = new Editor({ extensions: createExtensions(), content: typeof back === 'string' ? back : back.html ?? back });
      expect(imgs(ed2).map((i) => i.wrap)).toEqual(['right', 'left', null]);
    });
  }
});

for (const [fmt, save, open] of [['DOCX', exportDocx, importDocx], ['ODT', exportOdt, importOdt]] as const) {
  it(fmt + ' fits images to page height and column width without stretching', async () => {
    const page = {...defaultPage(), landscape:true, cols:2};
    const image = (width:number, height:number) => ({type:'image', attrs:{src:PNG,width,height}});
    const doc = {type:'doc', content:[{type:'paragraph', content:[image(1200,600), image(200,2000)]}]};
    const {html} = await open(await save(doc,'Test',page));
    const div = document.createElement('div');
    div.innerHTML = html;
    const [wide,tall] = Array.from(div.querySelectorAll('img'));
    expect(wide.width).toBe(441);
    expect(wide.height).toBe(221);
    expect(tall.width).toBe(60);
    expect(tall.height).toBe(601);
  });
}
