import type { EditableSlide } from './edit-session';
import type { Slide, SlideObject } from './model';
import { attr, child, children, emu, isTrue, number } from './ooxml';

export const footerRoles = ['dt', 'ftr', 'sldNum'] as const;
export type FooterRole = typeof footerRoles[number];
export const isFooter = (role?: string): role is FooterRole => footerRoles.some(r => r === role);
export interface Footers {
  dt: false | { fixed?: string };
  ftr: false | string;
  sldNum: boolean;
  hideTitle: boolean;
}
export type FooterBoxes = Partial<Record<FooterRole, { x: number; y: number; width: number; height: number }>>;
export const emptyFooters: Footers = { dt: false, ftr: false, sldNum: false, hideTitle: false };

export function footerPlaceholder(shape: Element) {
  return child(child(child(shape, 'nvSpPr'), 'nvPr'), 'ph');
}

export function footerDate(date = new Date()) {
  return [date.getFullYear(), date.getMonth() + 1, date.getDate()].join('/');
}

export function footerText(values: Partial<Footers>, key: FooterRole, page: number) {
  if (!values[key]) return '';
  if (key === 'dt' && values.dt) return values.dt.fixed ?? footerDate();
  return key === 'sldNum' ? String(page) : values.ftr || '';
}

export function defaultFooterBox(key: FooterRole, size: { width: number; height: number }) {
  const { width, height } = size;
  const [start, end] = key === 'dt' ? [0.04, 0.27] : key === 'ftr' ? [0.28, 0.82] : [0.83, 0.96];
  return { x: width * start, y: height * 0.915, width: width * (end - start), height: height * 0.065 };
}

// Unused template placeholders are common. Only explicit flags or concrete pages indicate visibility.
export function readFooters(root: Element, pages: Slide[]) {
  const hf = child(root, 'hf');
  const shapes = children(child(child(root, 'cSld'), 'spTree'), 'sp');
  const boxes: FooterBoxes = {};
  const values = { ...emptyFooters };
  for (const key of footerRoles) {
    const template = shapes.find(shape => attr(footerPlaceholder(shape), 'type') === key);
    const transform = child(child(template, 'spPr'), 'xfrm');
    const off = child(transform, 'off'), ext = child(transform, 'ext');
    if (off && ext) boxes[key] = { x: emu(number(off, 'x')), y: emu(number(off, 'y')),
      width: emu(number(ext, 'cx')), height: emu(number(ext, 'cy')) };
    const flag = attr(hf, key);
    const concrete = flag === undefined || !template
      ? pages.map(p => p.objects.find(o => o.placeholder?.role === key)).find(Boolean) : undefined;
    if (!concrete && !isTrue(flag)) continue;
    const runs = concrete?.kind === 'shape' && concrete.text?.paragraphs.flatMap(p => p.runs);
    const text = runs ? runs.map(r => r.text).join('') :
      Array.from(template?.getElementsByTagNameNS('*', 't') ?? []).map(n => n.textContent).join('');
    if (key === 'dt') {
      const auto = runs ? runs.some(r => r.field?.startsWith('datetime')) : template?.getElementsByTagNameNS('*', 'fld').length;
      values.dt = auto || !text ? {} : { fixed: text };
    } else if (key === 'ftr') values.ftr = text;
    else values.sldNum = true;
  }
  return { values, boxes };
}

// Apply only the touched fields. Changing the number must not overwrite page-specific dates or labels.
export function footerPatch(slide: EditableSlide, parent?: EditableSlide): Partial<Footers> {
  const inherited = parent && !slide.source && !slide.duplicate
    ? effectiveFooters(parent) : parent?.footerEdit ?? {};
  const local = slide.footerEdit ?? {};
  if (slide.design?.titleLayout && parent) {
    const hidden = inherited.hideTitle ?? parent.design?.footers?.hideTitle;
    if (hidden) return inherited.hideTitle === true ? { ...emptyFooters } : local;
    if (inherited.hideTitle === false) return { ...parent.design?.footers, ...inherited, ...local };
  }
  return { ...inherited, ...local };
}

export function footerBox(slide: EditableSlide, parent: EditableSlide | undefined, key: FooterRole,
  size: { width: number; height: number }) {
  return slide.footerMoves?.[key] ?? slide.design?.footerBoxes?.[key] ??
    parent?.footerMoves?.[key] ?? parent?.design?.footerBoxes?.[key] ?? defaultFooterBox(key, size);
}

export function effectiveFooters(slide: EditableSlide, parent?: EditableSlide) {
  return { ...emptyFooters, ...slide.design?.footers, ...footerPatch(slide, parent) };
}

function updateFields(object: SlideObject, page: number): SlideObject {
  if (object.kind !== 'shape' || !object.text || !object.text.paragraphs.some(p => p.runs.some(r => r.field))) return object;
  let changed = false;
  const paragraphs = object.text.paragraphs.map(p => ({ ...p, runs: p.runs.map(r => {
    const value = r.field === 'slidenum' ? String(page) : r.field === 'datetime1' ? footerDate() : r.text;
    if (value === r.text) return r;
    changed = true;
    return { ...r, text: value };
  }) }));
  return changed ? { ...object, text: { ...object.text, paragraphs } } : object;
}

export function refreshFields<T extends Slide>(slide: T, page: number): T {
  const objects = slide.objects.map(o => updateFields(o, page));
  return objects.some((o, i) => o !== slide.objects[i]) ? { ...slide, objects } : slide;
}
