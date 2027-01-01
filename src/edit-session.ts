import { refreshFields, type FooterBoxes, type Footers } from './footers';
import { withBodyLevel } from './body-levels';
import { inheritMasterDesign } from './master-design';
import type { Fill, Paragraph, Presentation, Shape, Slide, SlideObject, TextBody, TextStyle } from './model';
import type { FontColor } from './font-colors';
import type { PptxSlideSource, PptxSource } from './pptx';
import { textAxes } from './text-layout';
import { changeList, numberParagraphs } from './lists';
import { mergeRunStyles, formatText, joinText, replaceText, type TextEdit, type RunStyle } from './edit-text';
import { eastAsianCharacter, fontFamilyForText } from './fonts';

export type SlideBackground = FontColor | Extract<Fill, { kind: 'linear' | 'image' | 'pattern' }> | null;

export interface EditableSlide extends Slide {
  source?: PptxSlideSource;
  duplicate?: true;
  footerEdit?: Partial<Footers>;
  footerMoves?: FooterBoxes;
  suspendedBackground?: Pick<EditableSlide, 'background' | 'backgroundOverride' | 'customBackground'>;
  backgroundOverride?: SlideBackground;
}
export interface EditablePresentation extends Presentation { slides: EditableSlide[] }

const textStyle: TextStyle = {
  font: 'Arial', eastAsianFont: 'Microsoft YaHei', size: 32, color: '#202124',
  bold: false, italic: false, underline: false, strike: false,
};
const emptyParagraph: Paragraph = {
  runs: [], style: textStyle, align: 'left', before: 0, after: 0, indent: 0, rightIndent: 0, firstLineIndent: 0,
};
export const emptyTextBody: TextBody = { paragraphs: [emptyParagraph], anchor: 't', padding: [4.8, 9.6, 4.8, 9.6], wrap: true };

const fromBody = (body: TextBody | undefined) => (body?.paragraphs ?? []).map((paragraph) =>
  ({ source: paragraph, runs: paragraph.runs.map((run) => ({ text: run.text, format: run.style, softBreak: run.text === '\n' })) }));

export function objectText(shape: Shape) {
  return joinText(fromBody(shape.text));
}

export function editableObject(slide: EditableSlide, shape: SlideObject) {
  return !shape.hidden && !shape.locked && manageableObject(slide, shape);
}

export function manageableObject(slide: EditableSlide, shape: SlideObject) {
  return shape.origin ? !shape.origin.readOnly : !slide.source?.original.objects.includes(shape);
}

export function resolveRunStyle(style: TextStyle | undefined, patch: RunStyle, paragraph?: Paragraph): TextStyle {
  const { reset, ...changes } = patch;
  const base = reset ? paragraph?.defaultStyle ?? paragraph?.style : style ?? paragraph?.style;
  return mergeRunStyles(base ?? textStyle, changes);
}

export function editObjectText(shape: SlideObject & Shape, change: TextEdit): SlideObject & Shape {
  const original = shape.text ?? emptyTextBody;
  const layout = 'body' in change ? change.body : undefined;
  const body = layout ? { ...original, ...layout, wrap: original.wrap || (layout.columns ?? 1) > 1 } : original;
  if (layout && !('text' in change) && !change.paragraph && !change.run) return { ...shape, text: body };
  const lines = fromBody(body);
  const updated = 'text' in change ? replaceText(lines, change, resolveRunStyle)
    : formatText(lines, change, resolveRunStyle, (source, edit) => {
      const { list, indentStep, ...style } = edit.paragraph ?? {};
      const paragraph = changeList(source ?? emptyParagraph, list, indentStep);
      return { ...paragraph, ...style, defaultStyle: paragraph.defaultStyle ?? paragraph.style,
        style: edit.run ? resolveRunStyle(paragraph.style, edit.run, paragraph) : paragraph.style };
    });
  const paragraphs = updated.map(({ source, runs }, index) => {
    let paragraph = source ?? emptyParagraph;
    if (index && source === updated[index - 1].source && paragraph.list?.kind === 'number' && paragraph.list.restart) {
      paragraph = { ...paragraph, list: { kind: 'number', type: paragraph.list.type } };
    }
    const result = { ...paragraph, runs: runs.map(({ text, format }) => ({ text, style: format ?? paragraph.style })) };
    return body.levels && !('text' in change) && change.paragraph?.indentStep
      ? withBodyLevel(result, body.paragraphs[index], body.levels) : result;
  });
  return { ...shape, text: { ...body, paragraphs: numberParagraphs(paragraphs) },
    textEdits: shape.origin ? [...(shape.textEdits ?? []), change] : undefined };
}

export function stylesInRange(shape: Shape, start: number, end: number) {
  const runs: TextStyle[] = [];
  const paragraphs: Paragraph[] = [];
  let offset = 0;
  for (const paragraph of (shape.text ?? emptyTextBody).paragraphs) {
    const first = offset;
    let atCaret: TextStyle | undefined;
    for (const { style, text } of paragraph.runs) {
      const next = offset + text.length;
      if (start === end && !atCaret && start >= offset && start <= next) {
        const index = start - offset;
        const character = index ? Array.from(text.slice(Math.max(0, index - 2), index)).at(-1) ?? '' : String.fromCodePoint(text.codePointAt(0) ?? 0);
        const family = fontFamilyForText(style, character);
        atCaret = family === style.font ? style : { ...style, font: family };
      } else if (start !== end && next > start && offset < end) {
        const selected = text.slice(Math.max(0, start - offset), end - offset);
        const family = fontFamilyForText(style, selected);
        runs.push(family === style.font ? style : { ...style, font: family });
        if (family !== style.font && Array.from(selected).some((character) => character.trim() && !eastAsianCharacter.test(character))) runs.push(style);
      }
      offset = next;
    }
    if (start === end ? start >= first && start <= offset : start <= offset && end > first) {
      paragraphs.push(paragraph);
      if (start === end || !paragraph.runs.length) runs.push(atCaret ?? paragraph.style);
    }
    offset++;
  }
  const body = shape.text ?? emptyTextBody;
  const bounds = shape.textTransform ?? shape.textBounds ?? shape.frame;
  const axes = textAxes(body, bounds);
  return { runs, paragraphs, boxes: [{ body, width: axes.frame.width - axes.body.padding[1] - axes.body.padding[3] }] };
}

export function createTextBox(document: Presentation, slide: EditableSlide): SlideObject & Shape {
  const width = document.width * 0.5;
  const height = document.height * 0.32;
  const count = slide.objects.filter((object) => object.kind === 'shape' && !object.origin && editableObject(slide, object)).length;
  const offset = (count % 8) * 12;
  return { kind: 'shape', geometry: 'rect', editableText: true, text: emptyTextBody, textBox: true,
    frame: { x: document.width / 4 + offset, y: document.height * 0.34 + offset, width, height, rotation: 0, flipX: false, flipY: false } };
}

interface HistoryEntry { source: PptxSource; document: EditablePresentation; page: number }

export class EditSession {
  document: EditablePresentation;
  saved?: EditablePresentation;
  slideClipboard?: EditableSlide[];
  objectClipboard?: SlideObject[];
  objectPasteCount = 0;
  private readonly past: HistoryEntry[] = [];
  private readonly future: HistoryEntry[] = [];

  constructor(presentation: Presentation, public source: PptxSource, restoredDraft = false) {
    this.document = { ...presentation, slides: source.slides.map((slide) => ({ ...slide.original, source: slide })) };
    // A browser draft has no confirmed file or host save point.
    if (!restoredDraft) this.saved = this.document;
  }

  get dirty() { return this.document !== this.saved; }
  get canUndo() { return this.past.length > 0; }
  get canRedo() { return this.future.length > 0; }

  apply(page: number, slides: EditableSlide[]) {
    this.past.push({ source: this.source, document: this.document, page });
    if (this.past.length > 100) this.past.shift();
    this.future.length = 0;
    this.document = { ...this.document, slides: slides[0]?.design ? inheritMasterDesign(slides) :
      slides.map((s, i) => s === this.document.slides[i] ? s : refreshFields(s, (this.source.firstNumber ?? 1) + i)) };
  }

  // Re-resolving master styles changes both the model and the XML used by subsequent saves.
  rebase(page: number, source: PptxSource) {
    this.apply(page, source.slides.map(slide => ({ ...slide.original, source: slide })));
    this.switchSource(source);
  }

  private switchSource(source: PptxSource) {
    if (this.source === source) return;
    this.source = source;
    // Copied object paths are only valid within the original package.
    this.slideClipboard = this.objectClipboard = undefined;
    this.objectPasteCount = 0;
  }

  // A continuous notes edit is one undo step. Saving or an intervening command ends it.
  editNotes(page: number, notes: string, previous?: EditablePresentation) {
    const slide = this.document.slides[page];
    if ((slide.notes ?? '') === notes) return this.document;
    if (previous === this.document && previous !== this.saved && this.past.length && !this.canRedo) {
      const slides = this.document.slides.slice();
      slides[page] = { ...slide, notes };
      this.document = { ...this.document, slides };
    } else this.replaceSlide(page, { ...slide, notes });
    return this.document;
  }

  replaceSlide(page: number, slide: EditableSlide) {
    const slides = this.document.slides.slice();
    slides[page] = slide;
    this.apply(page, slides);
  }

  undo(page: number) {
    return this.restore(page, this.past, this.future);
  }

  redo(page: number) {
    return this.restore(page, this.future, this.past);
  }

  private restore(page: number, from: HistoryEntry[], to: HistoryEntry[]) {
    const entry = from.pop();
    if (!entry) return;
    to.push({ page, source: this.source, document: this.document });
    this.switchSource(entry.source);
    this.document = entry.document;
    return entry.page;
  }
}

export function copySlideObject(object: SlideObject, sourcePart?: string): SlideObject {
  const origin = object.origin && { ...object.origin, copyPart: object.origin.copyPart ?? sourcePart };
  if (object.kind === 'group' && !object.diagramPart) {
    return { ...object, origin, children: object.children.map((child) => copySlideObject(child, sourcePart)) };
  }
  return { ...object, origin, placeholder: undefined };
}
