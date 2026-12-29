import { afterEach, expect, it, vi } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { saveAsTemplate, openTemplates, signatureDialog } from '../src/writer/extras';

const key = 'obp.tpls.v1', root = document.body;
let ed: Editor;
afterEach(() => {
  vi.restoreAllMocks();
  ed?.destroy();
  root.replaceChildren();
  localStorage.removeItem(key);
});
const make = () => ed = new Editor({extensions:createExtensions(), content:'<p>Dokument oryginalny</p>'});
const stored = () => JSON.stringify([{name:'Mój wzór',html:'<p>Zachowany wzór</p>',at:1}]);

it('nie nadpisuje zapisanego wzoru treścią innego dokumentu otwartego podczas dialogu', async () => {
  make();
  localStorage.setItem(key, stored());
  const pending = saveAsTemplate(root, ed, 'Mój wzór');
  ed.commands.setContent('<p>Inny dokument</p>');
  root.querySelector<HTMLButtonElement>('.primary')!.click();
  await pending;
  expect(localStorage.getItem(key)).toBe(stored());
  expect(root.querySelector('.toast')?.textContent).toContain('Dokument się zmienił');
});

it('nie dopisuje wzoru do dokumentu podmienionego, gdy okno wzorów było otwarte', () => {
  make();
  localStorage.setItem(key, stored());
  openTemplates(root, ed);
  ed.commands.setContent('<p>Inny dokument</p>');
  root.querySelector<HTMLButtonElement>('[data-use]')!.click();
  expect(ed.getText()).toBe('Inny dokument');
  expect(root.querySelector('.toast')?.textContent).toContain('Dokument się zmienił');
  expect(root.querySelector('[data-use]')).toBeNull();
});

it('nie wstawia podpisu do innego dokumentu otwartego w trakcie rysowania', () => {
  make();
  const ctx = {beginPath:vi.fn(),moveTo:vi.fn(),lineTo:vi.fn(),stroke:vi.fn(),getImageData:vi.fn()};
  vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockReturnValue(ctx as unknown as CanvasRenderingContext2D);
  signatureDialog(root, ed);
  const cv = root.querySelector('canvas')!;
  Object.defineProperty(cv,'setPointerCapture',{value:vi.fn()});
  vi.spyOn(cv,'getBoundingClientRect').mockReturnValue({x:0,y:0,left:0,top:0,right:520,bottom:180,width:520,height:180,toJSON:()=>({})});
  cv.dispatchEvent(Object.assign(new MouseEvent('pointerdown',{clientX:10,clientY:20}),{pointerId:1}));
  expect(ctx.stroke).toHaveBeenCalled();
  ed.commands.setContent('<p>Inny dokument</p>');
  root.querySelector<HTMLButtonElement>('.primary')!.click();
  expect(ctx.getImageData).not.toHaveBeenCalled();
  expect(ed.getText()).toBe('Inny dokument');
  expect(root.querySelector('.toast')?.textContent).toContain('Nie wstawiono podpisu');
  expect(root.querySelector('canvas')).not.toBeNull();
});
