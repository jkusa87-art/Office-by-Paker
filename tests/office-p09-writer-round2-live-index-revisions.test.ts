import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {fullText} from '../src/writer/fields';
import {mountOutline} from '../src/writer/everyday';
it('live outline and figure/content indexes omit deleted words without changing the source revision',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<h1>New <span data-del data-id="d">obsolete</span>title</h1><h2><span data-del data-id="e">removed chapter</span></h2><p>Rysunek <span data-seq="Rysunek">1</span>: <span data-del data-id="f">old </span>new</p><div data-toc></div><div data-lof></div>'});
 const host=document.createElement('div');document.body.appendChild(host);
 try{
  const outline=mountOutline(ed,host,()=>{});outline.set(true);
  expect(fullText(ed.state.doc.child(0))).toBe('New title');
  expect(host.querySelector('.outline')?.textContent).toContain('New title');
  expect(host.querySelector('.outline')?.textContent).not.toContain('removed chapter');
  const toc=ed.view.dom.querySelector('[data-toc]'),lof=ed.view.dom.querySelector('[data-lof]');
  expect(toc?.textContent).toContain('New title');
  expect(toc?.textContent).not.toContain('obsolete');
  expect(lof?.textContent).toContain('Rysunek 1: new');
  expect(lof?.textContent).not.toContain('old ');
  expect(ed.getHTML()).toContain('data-del');
 }finally{ed.destroy();host.remove();}
});
