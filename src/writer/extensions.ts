import { TableLayoutFormat } from './tableLayout';
import StarterKit from '@tiptap/starter-kit';
import { PageSection, WriterDocument } from './pagesections';
import { TextStyleKit } from '@tiptap/extension-text-style';
import TextAlign from '@tiptap/extension-text-align';
import Highlight from '@tiptap/extension-highlight';
import Image from '@tiptap/extension-image';
import { TableKit } from '@tiptap/extension-table';
import { FindExtension } from './find';
import Superscript from '@tiptap/extension-superscript';
import Subscript from '@tiptap/extension-subscript';
import { Equation, Footnote, Toc, Lof, Columns, CellFormat, ImageWrap, ListStyle, Comment, PageBreak, ParaStyle } from './nodes';
import { Bookmark, Fields, SeqField, XRef } from './fields';
import { MergeField } from './mailmerge';
import { ParaFormat } from './paragraph';
import { TabStops } from './tabstops';
import { AutoCorrect } from './autocorrect';
import { FormFields } from './formfields';
import { Deletion, Insertion, TrackChanges } from './track';
import { TaskList, TaskItem } from '@tiptap/extension-list';
import { AlignKeys, Everyday } from './everyday';
import { Control, Controls, DocChart, DocObject, ParaFrames, WordShape } from './objects';
import { CharacterFormat, DecorationVariants } from './characterFormat';

export function createExtensions() {
  return [
    // Strona pozioma na końcu dokumentu nie dostaje za sobą pustej strony pionowej.
    StarterKit.configure({ link: { openOnClick: false, autolink: true }, document: false, trailingNode: { notAfter: ['paragraph', 'pageSection'] } }),
    WriterDocument,
    PageSection,
    TextStyleKit,
    DecorationVariants,
    CharacterFormat,
    TextAlign.configure({ types: ['heading', 'paragraph'] }),
    Highlight.configure({ multicolor: true }),
    Image.configure({ inline: true, allowBase64: true }),
    TableKit.configure({ table: { resizable: true } }),
    FindExtension,
    Superscript,
    Subscript,
    Footnote,
    Equation,
    Toc,
    Lof,
    Comment,
    PageBreak,
    ParaStyle,
    ParaFormat,
    TabStops,
    SeqField,
    XRef,
    Bookmark,
    Fields,
    Columns,
    CellFormat,
    TableLayoutFormat,
    ImageWrap,
    ListStyle,
    MergeField,
    AutoCorrect,
    FormFields,
    Insertion,
    Deletion,
    TrackChanges,
    TaskList,
    TaskItem.configure({ nested: true }),
    Everyday,
    AlignKeys,
    WordShape,
    DocChart,
    DocObject,
    Control,
    Controls,
    ParaFrames,
  ];
}
