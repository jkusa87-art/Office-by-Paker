// Niszczy edytory TipTap po każdym teście, żeby ich timery nie odpalały się po zamknięciu jsdom.
import { afterEach } from 'vitest';
import { Editor } from '@tiptap/core';

const live = new Set<Editor>();
const proto = Editor.prototype as unknown as { createView: (...a: unknown[]) => unknown };
const orig = proto.createView;
proto.createView = function (this: Editor, ...a: unknown[]) { live.add(this); return orig.apply(this, a); };
afterEach(() => { for (const e of live) { try { if (!e.isDestroyed) e.destroy(); } catch { /* już zniszczony */ } } live.clear(); });
