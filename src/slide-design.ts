import { isFooter } from './footers';
import { t } from './i18n';
import { editableObject, objectText, type SlideBackground, type EditableSlide } from './edit-session';
import type { Frame, Insets, Placeholder, SlideObject } from './model';
import { followConnections } from './connectors';
import { objectWithFrame } from './object-resize';
import type { PptxSource, SlideLayout } from './pptx';

const title = (slot: Placeholder) => slot.role === 'title' || slot.role === 'ctrTitle';
const layoutNames = new Map<string, Parameters<typeof t>[0]>([
  ['Title Slide', '标题幻灯片'], ['Title and Content', '标题和内容'], ['Section Header', '节标题'],
  ['Two Content', '两栏内容'], ['Comparison', '比较'], ['Title Only', '仅标题'], ['Blank', '空白'],
  ['Content with Caption', '内容与题注'], ['Picture with Caption', '图片与题注'],
  ['Title and Vertical Text', '标题与竖排文字'], ['Vertical Title and Text', '竖排标题与文字'],
] as const);

export function layoutName(layout: SlideLayout) {
  const key = layoutNames.get(layout.name);
  return key ? t(key) : layout.name;
}

export function placeholderName(slot: Placeholder) {
  if (slot.role === 'dt') return t('日期');
  if (slot.role === 'ftr') return t('页脚');
  if (slot.role === 'sldNum') return t('幻灯片编号');
  if (slot.role === 'pic') return t('图片');
  return title(slot) ? t('标题') : slot.role === 'subTitle' ? t('副标题') : t('正文');
}

export function centeredCrop(frame: Pick<Frame, 'width' | 'height'>, width: number, height: number): Insets {
  if (!frame.width || !frame.height || !width || !height) return [0, 0, 0, 0];
  const ratio = frame.width * height / (frame.height * width);
  const x = Math.min(0.49999, Math.max(0, (1 - ratio) / 2));
  const y = Math.min(0.49999, Math.max(0, (1 - 1 / ratio) / 2));
  return [x, y, x, y];
}

export type BackgroundFit = 'cover' | 'contain' | 'stretch';

export function backgroundPlacement(slide: Pick<Frame, 'width' | 'height'>,
  image: Pick<HTMLImageElement, 'naturalWidth' | 'naturalHeight'>, fit: BackgroundFit) {
  const { naturalWidth: width, naturalHeight: height } = image;
  const empty: Insets = [0, 0, 0, 0];
  return {
    crop: fit === 'cover' ? centeredCrop(slide, width, height) : empty,
    // Contain is the inverse of cropping. Inset the destination instead of trimming the bitmap.
    inset: fit === 'contain' ? centeredCrop({ width, height }, slide.width, slide.height) : empty,
  };
}

function createSlots(layout: SlideLayout, includeFooters = false): SlideObject[] {
  const slots = includeFooters ? [...layout.objects, ...layout.footerSlots ?? []] : layout.objects;
  return slots.map(object => ({
    ...object, origin: undefined, linkKey: undefined, name: object.placeholder ? placeholderName(object.placeholder) : object.name,
    placeholder: object.placeholder && isFooter(object.placeholder.role)
      ? { ...object.placeholder, inheritedFrame: object.frame } : object.placeholder,
  }));
}

export function slideFromLayout(layout: SlideLayout): EditableSlide {
  return { name: layoutName(layout), layoutPart: layout.part, fontPalette: layout.fontPalette,
    background: layout.background, masterObjects: layout.masterObjects, layoutObjects: layout.layoutObjects,
    objects: createSlots(layout, true), omitted: layout.omitted };
}

// Background priority is slide > layout > master. Only reset overrides on
// slides linked to this master and layouts actually used by those slides.
export function masterBackgroundScope(slides: EditableSlide[], source: PptxSource, master: string) {
  const layouts = new Map(source.layouts.map(layout => [layout.part, layout]));
  const layoutOverrides = new Set<string>();
  const slideOverrides = new Set<EditableSlide>();
  let total = 0, overridden = 0;
  for (const slide of slides) {
    const part = slide.layoutPart ?? (!slide.source ? source.blankLayout : undefined);
    const layout = part ? layouts.get(part) : undefined;
    const owner = layout?.masterPart ?? (!part && !slide.source ? source.masterPart : undefined);
    if (owner !== master) continue;
    total++;
    if (slide.customBackground || layout?.customBackground) overridden++;
    if (slide.customBackground) slideOverrides.add(slide);
    if (layout?.customBackground) layoutOverrides.add(layout.part);
  }
  return { total, overridden, layoutOverrides, slideOverrides };
}

export function withBackground(slide: EditableSlide, color: SlideBackground, layout?: SlideLayout): EditableSlide {
  if (color && 'kind' in color) return { ...slide, backgroundOverride: color, customBackground: true, background: color };
  const scheme = color?.colorScheme;
  const resolved = scheme ? slide.fontPalette?.theme.find(item => item.colorScheme?.slot === scheme.slot &&
    item.colorScheme?.shade === scheme.shade) ?? color : color;
  return { ...slide, backgroundOverride: resolved, customBackground: Boolean(resolved),
    background: resolved ? { kind: 'solid', color: resolved.color } : layout?.background ?? slide.inheritedBackground };
}

// Match titles separately so the first body slot never consumes a title, even on custom layouts.
export function applyLayout(slide: EditableSlide, layout: SlideLayout): EditableSlide {
  const slots = createSlots(layout);
  const remaining = new Set(slots);
  const targets = new Map<SlideObject, SlideObject>();
  const eligible = (object: SlideObject) => object.placeholder && editableObject(slide, object) &&
    (object.placeholder.role === 'pic' ? object.kind === 'shape' || object.kind === 'picture' :
      object.kind === 'shape' && object.editableText && ['title', 'ctrTitle', 'subTitle', 'body', 'obj'].includes(object.placeholder.role));
  // A table, image or field already occupying a content slot must not get a second, empty text box over it.
  for (const object of slide.objects) {
    if (!object.placeholder || eligible(object)) continue;
    for (const slot of remaining) if (slot.placeholder?.index === object.placeholder.index) remaining.delete(slot);
  }
  const candidates = slide.objects.filter(eligible);
  for (const exact of [true, false]) {
    for (const object of candidates) {
      if (targets.has(object)) continue;
      const ph = object.placeholder!;
      const match = [...remaining].find(({ placeholder: target }) =>
        target && title(target) === title(ph) && (target.role === 'pic') === (ph.role === 'pic') && (!exact || target.index === ph.index));
      if (match) {
        targets.set(object, match);
        remaining.delete(match);
      }
    }
  }
  const objects: SlideObject[] = [];
  for (const object of slide.objects) {
    const target = targets.get(object);
    if (target) {
      const updated = { ...fitSlot(object, target.frame), placeholder: target.placeholder };
      if (updated.kind === 'shape' && target.kind === 'shape') updated.prompt = target.prompt;
      if (updated.kind === 'shape' && updated.text && target.kind === 'shape' && target.text &&
        updated.text.direction !== target.text.direction) {
        updated.text = { ...updated.text, direction: target.text.direction };
      }
      objects.push(updated);
    } else if (object.kind === 'picture' && eligible(object)) {
      objects.push({ ...object, placeholder: undefined });
    } else if (object.kind === 'shape' && eligible(object)) {
      // A layout with fewer slots must never discard user text.
      if (objectText(object) || object.fill || object.stroke) objects.push({ ...object, placeholder: undefined, prompt: undefined });
    } else objects.push(object);
  }
  // Keep freeform artwork above newly created empty slots.
  const changed = slide.layoutPart !== layout.part;
  const result: EditableSlide = { ...slide, objects: followConnections(slide.objects, [...remaining, ...objects]), layoutPart: layout.part };
  if (!changed) return result;
  // Explicit layout settings govern title exceptions. Keep local fields when a template has no policy.
  const additions = createSlots(layout, true).filter(o => isFooter(o.placeholder?.role));
  result.objects = result.objects.filter(o => !isFooter(o.placeholder?.role) ||
    (!layout.disabledFooters?.includes(o.placeholder.role) && !additions.some(a => a.placeholder?.role === o.placeholder?.role)));
  result.objects.push(...additions);
  result.masterObjects = layout.masterObjects;
  result.layoutObjects = layout.layoutObjects;
  result.fontPalette = layout.fontPalette;
  result.background = slide.customBackground ? slide.background : layout.background;
  if (slide.backgroundOverride) return withBackground(result, slide.backgroundOverride);
  return result;
}

export type LayoutRole = 'title' | 'subTitle' | 'body' | 'pic';

export function canAddPlaceholder(slide: EditableSlide, role: string) {
  return slide.design?.kind === 'layout' && (role !== 'title' ||
    !slide.objects.some(object => object.placeholder && title(object.placeholder)));
}

export function createLayoutPlaceholder(slide: EditableSlide, role: LayoutRole,
  size: Pick<Frame, 'width' | 'height'>): SlideObject | undefined {
  if (!canAddPlaceholder(slide, role)) return;
  // Reserve hidden fields and existing slide bindings, even after removing a slot in this draft.
  const used = new Set(slide.design?.reservedIndices);
  let count = 0;
  for (const { placeholder } of slide.objects) {
    if (!placeholder) continue;
    used.add(placeholder.index);
    if (placeholder.role === role) count++;
  }
  let index = role === 'title' ? 0 : 1;
  while (used.has(index)) index++;
  const placeholder = { role, index };
  const [left, top, width, height] = {
    title: [0.06, 0.05, 0.88, 0.15], subTitle: [0.06, 0.21, 0.88, 0.1],
    body: [0.06, 0.34, 0.42, 0.56], pic: [0.52, 0.34, 0.42, 0.56],
  }[role];
  const dx = (count % 5) * 0.012;
  return { kind: 'shape', geometry: 'rect', editableText: true, placeholder, name: placeholderName(placeholder),
    frame: { x: size.width * (left + dx), y: size.height * (top + dx),
      width: size.width * width, height: size.height * height, rotation: 0, flipX: false, flipY: false } };
}

export function pasteLayoutPlaceholder(slide: EditableSlide, object: SlideObject, size: Pick<Frame, 'width' | 'height'>) {
  const ph = object.placeholder;
  if (!ph || !canAddPlaceholder(slide, title(ph) ? 'title' : ph.role)) return;
  // Cutting and pasting within the original layout must keep the XML and linked content.
  if (object.origin && slide.source?.original.objects.some(o => o.origin === object.origin) &&
    !slide.objects.some(o => o.placeholder?.index === ph.index)) return object;
  const role = title(ph) ? 'title' : ph.role === 'pic' || ph.role === 'subTitle' ? ph.role : 'body';
  const copy = createLayoutPlaceholder(slide, role, size);
  if (copy?.placeholder && object.kind === 'shape') return { ...copy, frame: object.frame, text: object.text,
    placeholder: { ...ph, index: copy.placeholder.index } };
}

function sameFrame(a: Frame, b: Frame) {
  return a.flipX === b.flipX && a.flipY === b.flipY &&
    (['x', 'y', 'width', 'height', 'rotation'] as const).every(k => Math.abs(a[k] - b[k]) < 0.001);
}

function fitSlot(object: SlideObject, frame: Frame) {
  const updated = objectWithFrame(object, frame);
  if (updated.kind !== 'picture' || (frame.width === object.frame.width && frame.height === object.frame.height)) return updated;
  const { image, crop } = updated.fill;
  const centered = (area: Frame) => centeredCrop(area, image.naturalWidth, image.naturalHeight);
  // Retain manual crops. Only recompute the automatic center crop on resize.
  if (!centered(object.frame).every((n, i) => Math.abs(n - crop[i]) < 0.00002)) return updated;
  return { ...updated, fill: { ...updated.fill, crop: centered(frame) } };
}

// Applying an edited layout is incremental. Reset Layout remains the explicit way to
// replace local positioning and restore previously deleted slots.
export function syncLayoutPlaceholders(pages: EditableSlide[], drafts: EditableSlide[], blankLayout?: string) {
  const byIndex = (objects: SlideObject[]) => new Map(objects.flatMap(o =>
    o.placeholder ? [[o.placeholder.index, o] as const] : []));
  const changes = new Map<string, { before: Map<number, SlideObject>; after: Map<number, SlideObject> }>();
  for (const draft of drafts) {
    if (draft.design?.kind !== 'layout' || !draft.source || draft.duplicate) continue;
    const original = draft.source.original.objects;
    if (original === draft.objects) continue;
    const before = byIndex(original), after = byIndex(draft.objects);
    if (before.size !== after.size || [...before].some(([id, o]) => after.get(id) !== o)) {
      changes.set(draft.source.part, { before, after });
    }
  }
  return pages.map(page => {
    const part = page.layoutPart ?? (!page.source ? blankLayout : undefined);
    const change = part && changes.get(part);
    if (!change) return page;
    const { before, after } = change;
    const occupied = byIndex(page.objects);
    const added: SlideObject[] = [];
    for (const [id, slot] of after) {
      if (before.has(id) || occupied.has(id) || slot.kind !== 'shape') continue;
      // The layout owns the prompt. The slide gets an empty, independently editable shape.
      added.push({ ...slot, origin: undefined, linkKey: undefined, text: undefined, textEdits: undefined,
        prompt: objectText(slot).trim() ? slot.text : undefined, editableText: slot.placeholder!.role !== 'pic' });
    }
    const objects: SlideObject[] = [];
    for (const object of page.objects) {
      const ph = object.placeholder;
      const old = ph && before.get(ph.index);
      if (!ph || !old || !editableObject(page, object) || (object.kind !== 'shape' && object.kind !== 'picture') ||
        (object.kind === 'shape' && !object.editableText && ph.role !== 'pic')) {
        objects.push(object);
        continue;
      }
      const slot = after.get(ph.index);
      if (!slot) {
        if (object.kind === 'picture' || objectText(object) || object.fill || object.stroke) {
          objects.push({ ...object, placeholder: undefined });
        }
      } else if (!sameFrame(old.frame, slot.frame) && sameFrame(object.frame, old.frame)) {
        objects.push(fitSlot(object, slot.frame));
      } else objects.push(object);
    }
    if (!added.length && objects.length === page.objects.length && objects.every((o, i) => o === page.objects[i])) return page;
    return { ...page, objects: followConnections(page.objects, [...added, ...objects]) };
  });
}
