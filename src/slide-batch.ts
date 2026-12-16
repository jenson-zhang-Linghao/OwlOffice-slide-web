import { t } from './i18n';
import type { EditableSlide } from './edit-session';
import type { Slide, SlideSection } from './model';

export function range(first: number, last: number) {
  return Array.from({ length: Math.abs(last - first) + 1 }, (_, i) => Math.min(first, last) + i);
}

export function selectSlides(previous: number[], anchor: number, index: number, extend: boolean, toggle: boolean) {
  if (extend) return [...new Set([...(toggle ? previous : []), ...range(anchor, index)])].sort((a, b) => a - b);
  if (!toggle) return [index];
  if (previous.includes(index)) return previous.length > 1 ? previous.filter(i => i !== index) : previous;
  return [...previous, index].sort((a, b) => a - b);
}

export interface SlideChange {
  slides: EditableSlide[];
  selected: number[];
}

export function insertCopies(slides: EditableSlide[], after: number, copies: EditableSlide[]): SlideChange {
  const section = slides[after].section;
  const inserted = copies.map((slide): EditableSlide => ({ ...slide, section, duplicate: slide.source ? true : undefined }));
  return { slides: [...slides.slice(0, after + 1), ...inserted, ...slides.slice(after + 1)],
    selected: inserted.map((_, i) => after + 1 + i) };
}

export function deleteSlides(slides: EditableSlide[], indices: number[]): SlideChange | undefined {
  const removed = new Set(indices);
  if (!removed.size || removed.size === slides.length) return;
  const next = slides.filter((_, index) => !removed.has(index));
  return { slides: next, selected: [Math.min(indices[0], next.length - 1)] };
}

// A drag uses an insertion gap in the original list. The selected pages form one block.
export function dropSlides(slides: EditableSlide[], indices: number[], gap: number): SlideChange | undefined {
  const moving = new Set(indices);
  const rest = slides.filter((_, i) => !moving.has(i));
  if (!rest.length) return;
  const first = gap - indices.filter(i => i < gap).length;
  if (indices.every((index, i) => index === first + i)) return;
  const section = (rest[first] ?? rest.at(-1)!).section;
  const block = indices.map(i => ({ ...slides[i], section }));
  return { slides: [...rest.slice(0, first), ...block, ...rest.slice(first)],
    selected: indices.map((_, i) => first + i) };
}

// Keyboard moves keep the gaps between disjoint selections and never swap two selected slides.
export function stepSlides(slides: EditableSlide[], indices: number[], step: -1 | 1): SlideChange | undefined {
  const selected = indices.map(i => i + step);
  if (!indices.length || selected[0] < 0 || selected.at(-1)! >= slides.length) return;
  const next = slides.slice();
  for (const index of step === 1 ? [...indices].reverse() : indices) {
    const other = next[index + step];
    next[index + step] = { ...next[index], section: other.section };
    next[index] = other;
  }
  return { slides: next, selected };
}

export function sectionRange(slides: Slide[], index: number) {
  const id = slides[index].section?.id;
  let start = index, end = index;
  while (start > 0 && slides[start - 1].section?.id === id) start--;
  while (end + 1 < slides.length && slides[end + 1].section?.id === id) end++;
  return { start, end };
}

export type SectionAction = 'add-section' | 'rename-section' | 'remove-section' | 'remove-sections';

export function newSection(name: string): SlideSection {
  return { name, id: newGuid() };
}

export function newGuid() {
  // getRandomValues is also available when a local office server is accessed over HTTP.
  const bytes = crypto.getRandomValues(new Uint8Array(16));
  bytes[6] = (bytes[6] & 15) | 64;
  bytes[8] = (bytes[8] & 63) | 128;
  const hex = Array.from(bytes, byte => byte.toString(16).padStart(2, '0')).join('').toUpperCase();
  return '{' + [hex.slice(0, 8), hex.slice(8, 12), hex.slice(12, 16), hex.slice(16, 20), hex.slice(20)].join('-') + '}';
}

export function changeSection(slides: EditableSlide[], index: number, action: SectionAction, name = '') {
  const { start, end } = sectionRange(slides, index);
  const current = slides[index].section;
  if (action === 'remove-sections') return slides.map(slide => ({ ...slide, section: undefined }));
  if (action === 'remove-section') {
    const section = slides[start - 1]?.section ?? slides[end + 1]?.section;
    return slides.map((slide, i) => i >= start && i <= end ? { ...slide, section } : slide);
  }
  if (!name.trim()) return slides;
  if (action === 'rename-section') {
    if (!current || current.name === name.trim()) return slides;
    const section = { ...current, name: name.trim() };
    return slides.map((slide, i) => i >= start && i <= end ? { ...slide, section } : slide);
  }
  if (index === start && current) return slides;
  const section = newSection(name.trim());
  const previous = index && !current ? newSection(t('默认节')) : undefined;
  return slides.map((slide, i) => {
    if (previous && i < index) return { ...slide, section: previous };
    return i >= index && i <= end ? { ...slide, section } : slide;
  });
}
