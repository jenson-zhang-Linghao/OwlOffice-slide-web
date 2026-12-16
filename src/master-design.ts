import type { EditableSlide } from './edit-session';
import type { PptxSource, SlideLayout } from './pptx';
import { createLayoutPlaceholder, type LayoutRole } from './slide-design';
import { t } from './i18n';

// The inherited layers are previews, never selectable objects or local XML.
export function inheritMasterDesign(slides: EditableSlide[]) {
  const masters = new Map(slides.filter(s => s.design?.kind === 'master').map(s => [s.design!.owner, s]));
  return slides.map(slide => {
    const node = slide.design;
    if (node?.kind !== 'layout') return slide;
    const master = masters.get(node.owner);
    if (!master) return slide;
    const background = slide.customBackground ? slide.background : master.background;
    if (background === slide.background && slide.masterObjects === master.objects) return slide;
    return { ...slide, masterObjects: master.objects, background };
  });
}

export function layoutActions(slides: EditableSlide[], index: number) {
  const node = slides[index]?.design;
  const layout = node?.kind === 'layout';
  const another = layout && slides.some((s, i) => i !== index && s.design?.owner === node.owner && s.design.kind === 'layout');
  return { add: !!node, duplicate: layout, rename: layout, delete: !!another && !node?.uses };
}

export type LayoutAction = keyof ReturnType<typeof layoutActions>;

export function changeLayoutTree(slides: EditableSlide[], index: number, action: LayoutAction, name?: string) {
  const current = slides[index], node = current?.design;
  if (!node || !layoutActions(slides, index)[action]) return;
  const result = slides.slice();
  if (action === 'delete') {
    result.splice(index, 1);
    return { slides: result, index: index - 1 };
  }
  const names = new Set(slides.filter(s => s.design?.owner === node.owner && s.design.kind === 'layout').map(s => s.name));
  if (action === 'rename') {
    const next = name?.trim();
    if (!next || next === current.name || names.has(next)) return;
    result[index] = { ...current, name: next };
    return { slides: result, index };
  }
  const base = action === 'duplicate' ? t('{0} 副本', current.name) : t('自定义版式');
  let label = base;
  for (let n = 2; names.has(label); n++) label = base + ' ' + n;
  const item: EditableSlide = action === 'duplicate' ? {
    ...current, duplicate: true, suspendedBackground: undefined, name: label,
    design: { ...node, uses: 0, overrides: 0, follow: false },
  } : {
    name: label, fontPalette: current.fontPalette, objects: [], omitted: 0,
    design: { kind: 'layout', owner: node.owner, uses: 0, overrides: 0 },
  };
  let at = index + 1;
  if (node.kind === 'master') while (result[at]?.design?.owner === node.owner) at++;
  result.splice(at, 0, item);
  return { slides: result, index: at };
}

// Clearing overrides is scoped to this master and only the layouts used by its slides.
// Unchecking restores the draft as it was, including changes made before checking.
export function toggleMasterFollow(slides: EditableSlide[], index: number, checked: boolean) {
  const node = slides[index].design!;
  return slides.map((slide, i) => {
    if (i === index) return { ...slide, design: { ...node, follow: checked } };
    if (node.kind !== 'master' || slide.design?.owner !== node.owner || !slide.design.uses) return slide;
    if (!checked && slide.suspendedBackground) {
      return { ...slide, ...slide.suspendedBackground, suspendedBackground: undefined };
    }
    if (!checked || !slide.customBackground) return slide;
    const { background, backgroundOverride, customBackground } = slide;
    return { ...slide, customBackground: false, backgroundOverride: null,
      suspendedBackground: { background, backgroundOverride, customBackground } };
  });
}

export function clearLinkedBackgrounds(pages: EditableSlide[], source: PptxSource, drafts: EditableSlide[]) {
  const masters = new Set<string>(), layouts = new Set<string>();
  for (const item of drafts) {
    if (!item.design?.follow) continue;
    if (item.design.kind === 'master') masters.add(item.design.owner);
    else if (item.source && !item.duplicate) layouts.add(item.source.part);
  }
  const owners = new Map(source.layouts.map(layout => [layout.part, layout.masterPart]));
  return pages.map(slide => {
    if (!slide.customBackground) return slide;
    const part = slide.layoutPart ?? (!slide.source ? source.blankLayout : undefined);
    const owner = part ? owners.get(part) : !slide.source ? source.masterPart : undefined;
    if (!(part && layouts.has(part)) && !(owner && masters.has(owner))) return slide;
    return { ...slide, backgroundOverride: null, customBackground: false, background: undefined };
  });
}

export function masterActions(slides: EditableSlide[], index: number) {
  const node = slides[index]?.design;
  const root = node?.kind === 'master';
  const removable = root && !node.uses && slides.some(s => s.design?.kind === 'master' && s.design.owner !== node.owner)
    && !slides.some(s => s.design?.owner === node.owner && s.design.uses);
  return { add: !!node, duplicate: root, rename: root, delete: removable };
}

function starterLayouts(master: EditableSlide, size: { width: number; height: number }) {
  const make = (type: string, name: string, roles: LayoutRole[]): EditableSlide => {
    const item: EditableSlide = { name, fontPalette: master.fontPalette, omitted: 0, objects: [],
      design: { kind: 'layout', owner: master.design!.owner, uses: 0, overrides: 0,
        layoutType: type, titleLayout: type === 'title' } };
    for (const role of roles) {
      const shape = createLayoutPlaceholder(item, role, size)!;
      if (type === 'title') shape.frame.y = size.height * (role === 'title' ? 0.32 : 0.51);
      if (role === 'body') Object.assign(shape.frame, { y: size.height * 0.24, width: size.width * 0.88, height: size.height * 0.64 });
      item.objects.push(shape);
    }
    return item;
  };
  return [make('title', t('标题幻灯片'), ['title', 'subTitle']), make('obj', t('标题和内容'), ['title', 'body']),
    make('blank', t('空白'), [])];
}

export function changeMasterTree(slides: EditableSlide[], index: number, action: LayoutAction, source: PptxSource,
  size: { width: number; height: number }, name?: string) {
  if (!masterActions(slides, index)[action]) return;
  const roots = slides.filter(s => s.design?.kind === 'master');
  const current = roots.find(s => s.design!.owner === slides[index].design!.owner)!;
  const family = slides.filter(s => s.design?.owner === current.design!.owner);
  const start = slides.indexOf(current);
  const result = slides.slice();
  if (action === 'delete') {
    result.splice(start, family.length);
    return { slides: result, index: start < result.length ? start : result.indexOf(roots.at(-2)!) };
  }
  const names = new Set(roots.map(s => s.name));
  if (action === 'rename') {
    const next = name?.trim();
    if (!next || names.has(next)) return;
    result[start] = { ...current, name: next };
    return { slides: result, index: start };
  }
  const base = action === 'duplicate' ? t('{0} 副本', current.name) : t('新建母版');
  let label = base;
  for (let n = 2; names.has(label); n++) label = base + ' ' + n;
  // Reserve even deleted originals: a pending copy may still need their XML.
  const used = new Set([...source.slides.map(s => s.part), ...roots.map(s => s.design!.owner)]);
  const prefix = source.mainPart.slice(0, source.mainPart.lastIndexOf('/') + 1) + 'slideMasters/slideMaster';
  let n = 1;
  while (used.has(prefix + n + '.xml')) n++;
  const owner = prefix + n + '.xml';
  const next = start + family.length;
  if (action === 'duplicate') {
    // Inherit immutable objects and the original package paths, but never the donor's page bindings.
    const copies = family.map(s => ({ ...s, name: s === current ? label : s.name, duplicate: true as const,
      suspendedBackground: undefined, design: { ...s.design!, owner, uses: 0, overrides: 0, follow: false } }));
    result.splice(next, 0, ...copies);
  } else {
    // Reuse theme and text styles only. Never inherit the donor's artwork or background.
    const donor = current.source!;
    const original: EditableSlide = { name: label, objects: [], omitted: 0, fontPalette: donor.original.fontPalette,
      masterTheme: donor.original.masterTheme, bodyLevels: donor.original.bodyLevels,
      design: { kind: 'master', owner, uses: 0, overrides: 0, freshMaster: true } };
    const master = { ...original, source: { ...donor, original }, duplicate: true as const,
      masterTheme: current.masterTheme, bodyLevels: current.bodyLevels };
    result.splice(next, 0, master, ...starterLayouts(master, size));
  }
  return { slides: result, index: next };
}

export function correspondingLayout(layouts: SlideLayout[], owner: string, current?: SlideLayout) {
  const choices = layouts.filter(l => l.masterPart === owner);
  return choices.find(l => l.type === current?.type && l.name === current.name)
    ?? choices.find(l => l.name === current?.name)
    ?? choices.find(l => l.type === current?.type)
    ?? choices.find(l => l.type === 'blank') ?? choices[0];
}
