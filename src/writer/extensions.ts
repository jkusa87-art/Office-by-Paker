import StarterKit from '@tiptap/starter-kit';
import { TextStyleKit } from '@tiptap/extension-text-style';
import TextAlign from '@tiptap/extension-text-align';
import Highlight from '@tiptap/extension-highlight';
import Image from '@tiptap/extension-image';
import { TableKit } from '@tiptap/extension-table';
import { FindExtension } from './find';
import Superscript from '@tiptap/extension-superscript';
import Subscript from '@tiptap/extension-subscript';
import { Footnote, Toc, Lof, Comment, PageBreak, ParaStyle } from './nodes';
import { ParaFormat } from './paragraph';
import { AutoCorrect } from './autocorrect';
import { Deletion, Insertion, TrackChanges } from './track';

export function createExtensions() {
  return [
    StarterKit.configure({ link: { openOnClick: false, autolink: true } }),
    TextStyleKit,
    TextAlign.configure({ types: ['heading', 'paragraph'] }),
    Highlight.configure({ multicolor: true }),
    Image.configure({ inline: true, allowBase64: true }),
    TableKit.configure({ table: { resizable: false } }),
    FindExtension,
    Superscript,
    Subscript,
    Footnote,
    Toc,
    Lof,
    Comment,
    PageBreak,
    ParaStyle,
    ParaFormat,
    AutoCorrect,
    Insertion,
    Deletion,
    TrackChanges,
  ];
}
