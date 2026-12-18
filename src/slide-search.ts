import { cellShape, updateCell } from './table-edit';
import { editableObject, editObjectText, type EditableSlide } from './edit-session';
import type { Presentation, SlideObject, TextBody } from './model';

export interface TextMatch {
  page: number;
  index: number;
  owner: SlideObject;
  order: number;
  body: TextBody;
  text: string;
  start: number;
  end: number;
  writable: boolean;
}

export function findText(deck: Presentation, query: string, exactCase: boolean, editable: boolean) {
  const hits: TextMatch[] = [];
  if (!query) return hits;
  const pattern = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), exactCase ? 'gu' : 'giu');
  for (const [page, slide] of deck.slides.entries()) {
    let order = 0;
    const search = (owner: SlideObject, body: TextBody | undefined, index: number, writable: boolean) => {
      order++;
      if (!body) return;
      const text = body.paragraphs.map(p => p.runs.map(run => run.text).join('')).join('\n');
      for (const match of text.matchAll(pattern)) {
        hits.push({ page, index, owner, order, body, text, start: match.index!, end: match.index! + match[0].length, writable });
      }
    };
    const visit = (object: SlideObject, index: number, allow: boolean) => {
      if (object.hidden) return;
      const writable = allow && editableObject(slide, object);
      if (object.kind === 'shape') search(object, object.text, index, writable && Boolean(object.editableText));
      if (object.kind === 'table') for (const cell of object.cells) search(object, cell.text, index, writable && Boolean(cell.editableText));
      if (object.kind === 'group') {
        // Diagram text belongs to a separate data part.
        const nested = writable && !object.diagramPart;
        for (const child of object.children) visit(child, index, nested);
      }
    };
    slide.objects.forEach((object, index) => visit(object, index, editable));
  }
  return hits;
}

export function replaceMatches(slides: EditableSlide[], hits: TextMatch[], replacement: string) {
  const grouped = new Map<number, Map<number, TextMatch[]>>();
  for (const hit of hits) {
    if (!hit.writable || hit.text.slice(hit.start, hit.end) === replacement) continue;
    const page = grouped.get(hit.page) ?? new Map<number, TextMatch[]>();
    const changes = page.get(hit.index) ?? [];
    changes.push(hit);
    page.set(hit.index, changes);
    grouped.set(hit.page, page);
  }
  let count = 0;
  const update = (object: SlideObject, changes: TextMatch[]): SlideObject => {
    if (object.kind === 'group') {
      const children = object.children.map(child => update(child, changes));
      return children.some((child, i) => child !== object.children[i]) ? { ...object, children } : object;
    }
    if (object.kind === 'table') {
      let table = object;
      for (const [i, cell] of object.cells.entries()) {
        if (!cell.editableText) continue;
        const matches = changes.filter(hit => hit.owner === object && hit.body === cell.text).sort((a, b) => b.start - a.start);
        if (!matches.length) continue;
        const shape = matches.reduce((shape, hit) => editObjectText(shape, { start: hit.start, end: hit.end, text: replacement }),
          cellShape(table, i));
        table = updateCell(table, i, shape);
        count += matches.length;
      }
      return table;
    }
    if (object.kind !== 'shape' || !object.editableText) return object;
    // Editing from the end preserves offsets even when the replacement has a different length.
    const matches = changes.filter(hit => hit.owner === object).sort((a, b) => b.start - a.start);
    count += matches.length;
    return matches.reduce((shape, hit) => editObjectText(shape, { start: hit.start, end: hit.end, text: replacement }), object);
  };
  const next = slides.slice();
  for (const [page, entries] of grouped) {
    const slide = slides[page];
    const objects = slide.objects.slice();
    for (const [index, changes] of entries) objects[index] = update(objects[index], changes);
    next[page] = { ...slide, objects };
  }
  return { slides: next, count };
}
