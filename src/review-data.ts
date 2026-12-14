import { t } from './i18n';
import type { Slide, SlideComment } from './model';
import { attr, child, children, type PptxPackage } from './ooxml';

export function notesBody(root?: Element) {
  const shapes = child(child(root, 'cSld'), 'spTree');
  return children(shapes, 'sp').find(shape => attr(child(child(child(shape, 'nvSpPr'), 'nvPr'), 'ph'), 'type') === 'body');
}

export function paragraphText(p: Element) {
  return Array.from(p.children).map(node => node.localName === 'br' ? '\n' : child(node, 't')?.textContent ?? '').join('');
}

export async function readReview(pack: PptxPackage, main: string, part: string, slide: Slide) {
  const notes = await pack.related(part, 'notesSlide');
  if (notes) {
    const body = child(notesBody(await pack.xml(notes)), 'txBody');
    slide.notes = children(body, 'p').map(paragraphText).join('\n');
  }
  const refs = Array.from((await pack.relationships(part)).values()).filter(ref => ['comment', 'comments'].includes(ref.type));
  for (const ref of refs) {
    const root = await pack.xml(ref.target);
    if (!root || root.localName !== 'cmLst' || root.namespaceURI !== (await pack.xml(main))?.namespaceURI) {
      slide.commentsLocked = true;
      continue;
    }
    const authors = await pack.related(main, 'commentAuthors');
    const names = new Map(children(authors ? await pack.xml(authors) : undefined, 'cmAuthor')
      .map(node => [attr(node, 'id'), attr(node, 'name')]));
    slide.comments = children(root, 'cm').map((cm, sourceIndex) => ({
      author: names.get(attr(cm, 'authorId')) || t('未知作者'), date: attr(cm, 'dt'),
      text: child(cm, 'text')?.textContent ?? '', sourceIndex,
    }));
    if (refs.length > 1 || children(root, 'cm').some(cm => child(cm, 'extLst'))) slide.commentsLocked = true;
  }
}

export function reviseComments(items: SlideComment[], index: number, text: string, author: string, date: string) {
  const trimmed = text.trim();
  if (!trimmed) return items;
  if (index < 0) return [...items, { text: trimmed, author: author.trim() || t('作者'), date }];
  return items.map((item, i) => i === index ? { ...item, text: trimmed } : item);
}

export function commentPage(slides: Slide[], page: number, direction: 1 | -1) {
  for (let i = 1; i < slides.length; i++) {
    const next = (page + direction * i + slides.length) % slides.length;
    if (slides[next].comments?.length) return next;
  }
}
