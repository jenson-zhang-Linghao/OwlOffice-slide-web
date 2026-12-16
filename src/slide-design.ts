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

function createSlots(layout: SlideLayout): SlideObject[] {
  return layout.objects.map(object => ({
    ...object, linkKey: undefined, name: object.placeholder ? placeholderName(object.placeholder) : object.name,
  }));
}

export function slideFromLayout(layout: SlideLayout): EditableSlide {
  return { name: layoutName(layout), layoutPart: layout.part, fontPalette: layout.fontPalette,
    background: layout.background, masterObjects: layout.masterObjects, layoutObjects: layout.layoutObjects,
    objects: createSlots(layout), omitted: layout.omitted };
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
    background: resolved ? { kind: 'solid', color: resolved.color } : layout?.background };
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
      const updated = { ...objectWithFrame(object, target.frame), placeholder: target.placeholder };
      if (updated.kind === 'shape' && updated.text && target.kind === 'shape' && target.text &&
        updated.text.direction !== target.text.direction) {
        updated.text = { ...updated.text, direction: target.text.direction };
      }
      objects.push(updated);
    } else if (object.kind === 'picture' && eligible(object)) {
      objects.push({ ...object, placeholder: undefined });
    } else if (object.kind === 'shape' && eligible(object)) {
      // A layout with fewer slots must never discard user text.
      if (objectText(object) || object.fill || object.stroke) objects.push({ ...object, placeholder: undefined });
    } else objects.push(object);
  }
  // Keep freeform artwork above newly created empty slots.
  const changed = slide.layoutPart !== layout.part;
  const result: EditableSlide = { ...slide, objects: followConnections(slide.objects, [...remaining, ...objects]), layoutPart: layout.part };
  if (!changed) return result;
  result.masterObjects = layout.masterObjects;
  result.layoutObjects = layout.layoutObjects;
  result.fontPalette = layout.fontPalette;
  result.background = slide.customBackground ? slide.background : layout.background;
  if (slide.backgroundOverride) return withBackground(result, slide.backgroundOverride);
  return result;
}
