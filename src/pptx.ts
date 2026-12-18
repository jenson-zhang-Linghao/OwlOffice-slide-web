import { t } from './i18n';
import { isFooter, readFooters, refreshFields, footerRoles } from './footers';
import { readMasterTheme } from './themes';
import { layoutName, masterBackgroundScope, placeholderName } from './slide-design';
import type { EditableSlide } from './edit-session';
import type { Frame, Presentation, Slide, SlideObject, SlideSection } from './model';
import { drawingFillNode, readEffects, readFill, readImageFill, readStroke, readTheme, themeFontPalette, type Theme } from './drawing';
import { attr, child, children, emu, isTrue, number, PptxPackage, relationshipId } from './ooxml';
import { readText } from './pptx-text';
import { readTable, type TableStyles } from './pptx-table';
import { supportedGeometry } from './shape-path';
import { readCustomGeometry } from './pptx-geometry';
import { readReview } from './review-data';
import { readChart } from './pptx-chart';
import { diagramPreview } from './diagram';

const titleTypes = new Set(['title', 'ctrTitle']);

function frameOf(...transforms: (Element | undefined)[]): Frame {
  const offset = transforms.map((node) => child(node, 'off')).find(Boolean);
  const extent = transforms.map((node) => child(node, 'ext')).find(Boolean);
  const get = (name: string) => transforms.map((node) => attr(node, name)).find((value) => value !== undefined);
  return {
    x: emu(number(offset, 'x')), y: emu(number(offset, 'y')),
    width: emu(number(extent, 'cx')), height: emu(number(extent, 'cy')),
    rotation: (Number(get('rot')) || 0) * Math.PI / 10800000,
    flipX: isTrue(get('flipH')), flipY: isTrue(get('flipV')),
  };
}

function shapeTextTransform(transform: Element | undefined, frame: Frame): Frame | undefined {
  if (!transform || !child(transform, 'off') || !child(transform, 'ext')) return;
  const text = frameOf(transform);
  if (text.width <= 0 || text.height <= 0) return;
  // SmartArt caches the text center in its parent's coordinate space, and its rotation relative to the shape.
  const dx = (text.x + text.width / 2) - (frame.x + frame.width / 2);
  const dy = (text.y + text.height / 2) - (frame.y + frame.height / 2);
  const cos = Math.cos(frame.rotation);
  const sin = Math.sin(frame.rotation);
  const x = (dx * cos + dy * sin) * (frame.flipX ? -1 : 1);
  const y = (dy * cos - dx * sin) * (frame.flipY ? -1 : 1);
  return { ...text, x: x + (frame.width - text.width) / 2, y: y + (frame.height - text.height) / 2 };
}

function placeholder(object: Element) {
  return child(child(object.firstElementChild ?? undefined, 'nvPr'), 'ph');
}

function matchingPlaceholder(root: Element | undefined, source: Element, allowIndex: boolean) {
  const role = attr(source, 'type') ?? 'obj';
  const index = attr(source, 'idx');
  const options = children(child(child(root, 'cSld'), 'spTree'), 'sp').flatMap((shape) => {
    const ph = placeholder(shape);
    return ph ? [{ shape, role: attr(ph, 'type') ?? 'obj', index: attr(ph, 'idx') }] : [];
  });
  if (allowIndex && index !== undefined) {
    const exact = options.find((item) => (item.index ?? '0') === index);
    if (exact) return exact.shape;
  }
  const typeMatch = options.find((item) => item.role === role);
  if (typeMatch) return typeMatch.shape;
  if (titleTypes.has(role)) return options.find((item) => titleTypes.has(item.role))?.shape;
  if (allowIndex && index === undefined) return options.find((item) => item.index === undefined && !titleTypes.has(item.role))?.shape;
  if (['obj', 'subTitle', 'chart', 'pic', 'tbl', 'clipArt', 'media'].includes(role)) return options.find((item) => item.role === 'body')?.shape;
}

interface ReadContext {
  pack: PptxPackage;
  part: string;
  theme: Theme;
  layout?: Element;
  layoutPart?: string;
  master?: Element;
  masterPart?: string;
  defaults?: Element;
  tableStyles?: TableStyles;
  onUnsupported: () => void;
}

function childFrameOf(transform: Element | undefined, frame: Frame) {
  const offset = child(transform, 'chOff');
  const extent = child(transform, 'chExt');
  return { x: emu(number(offset, 'x')), y: emu(number(offset, 'y')),
    width: emu(number(extent, 'cx')) || frame.width, height: emu(number(extent, 'cy')) || frame.height };
}

async function groupStyle(properties: Element | undefined, ctx: ReadContext) {
  const node = drawingFillNode(properties);
  const inheritFill = node?.localName === 'grpFill';
  const fill = node && !inheritFill ? await readFill(node, undefined, ctx.part, ctx) : undefined;
  return { fill, inheritFill, effects: readEffects([properties], undefined, ctx.theme) };
}

async function readDiagram(element: Element, frame: Frame, ctx: ReadContext, depth: number): Promise<SlideObject | undefined> {
  const { pack, part, theme, onUnsupported } = ctx;
  const relationships = await pack.relationships(part);
  const model = relationships.get(relationshipId(element, 'dm') ?? '');
  const root = model?.type === 'diagramData' ? await pack.xml(model.target) : undefined;
  if (!model || root?.localName !== 'dataModel') return;
  const extension = root.getElementsByTagNameNS('http://schemas.microsoft.com/office/drawing/2008/diagram', 'dataModelExt')[0];
  const id = attr(extension, 'relId') ?? (extension && relationshipId(extension));
  const related = await pack.relationships(model.target);
  const local = Array.from(related.values()).filter(r => r.type === 'diagramDrawing');
  const candidates = [related.get(id ?? ''), relationships.get(id ?? ''), local.length === 1 ? local[0] : undefined];
  const tried = new Set<string>([part]);
  for (const drawing of candidates) {
    if (drawing?.type !== 'diagramDrawing' || tried.has(drawing.target)) continue;
    tried.add(drawing.target);
    const tree = child(await pack.xml(drawing.target), 'spTree');
    if (!tree) continue;
    const drawingContext = { pack, part: drawing.target, theme, onUnsupported };
    const items = await readObjects(tree, drawingContext, false, depth + 1);
    if (!items.length) continue;
    return { kind: 'group', frame, children: items, diagramPart: drawing.target,
      ...await groupStyle(child(tree, 'grpSpPr'), drawingContext),
      childFrame: childFrameOf(child(child(tree, 'grpSpPr'), 'xfrm'), frame) };
  }
  const rel = relationships.get(relationshipId(element, 'lo') ?? '');
  const layout = rel?.type === 'diagramLayout' ? await pack.xml(rel.target) : undefined;
  return diagramPreview(root, layout, model.target, frame, theme);
}

async function readObjects(tree: Element | undefined, ctx: ReadContext, decorations = false, depth = 0,
  parentPath?: string): Promise<SlideObject[]> {
  if (depth > 64) { ctx.onUnsupported(); return []; }
  const nodes = Array.from(tree?.children ?? []);
  const pathFor = (index: number) => parentPath ? `${parentPath}/${index}` : String(index);
  const result = await Promise.all(nodes.map(async (object, index): Promise<SlideObject | SlideObject[] | undefined> => {
    if (object.localName === 'AlternateContent') {
      const fallback = child(object, 'Fallback');
      let best: { items: SlideObject[]; omitted: number } | undefined;
      for (const branch of [...children(object, 'Choice'), ...(fallback ? [fallback] : [])]) {
        let omitted = 0;
        const items = await readObjects(branch, { ...ctx, onUnsupported: () => { omitted++; } }, decorations, depth + 1);
        if (!items.length) continue;
        // Prefer an embedded preview over a reconstructed SmartArt layout.
        if (!omitted && !items.some(item => item.kind === 'group' && item.diagramFallback)) return items;
        if (!best || omitted < best.omitted) best = { items, omitted };
      }
      for (let i = 0; i < (best?.omitted ?? 1); i++) ctx.onUnsupported();
      return best?.items;
    }
    if (object.localName === 'grpSp') {
      const properties = child(object, 'grpSpPr');
      const transform = child(properties, 'xfrm');
      const frame = frameOf(transform);
      const items = await readObjects(object, ctx, decorations, depth + 1, parentPath === undefined ? undefined : pathFor(index));
      const managed = Array.from(object.children).filter((entry) => !['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(entry.localName));
      const locks = child(child(child(object, 'nvGrpSpPr'), 'cNvGrpSpPr'), 'grpSpLocks');
      const ungroupable = items.length === managed.length && items.every((item) => item.origin && !item.origin.readOnly) &&
        !isTrue(attr(locks, 'noUngrp')) && !Array.from(properties?.children ?? []).some((item) => item.localName !== 'xfrm') &&
        !Array.from(object.attributes).some((item) => item.namespaceURI?.endsWith('/markup-compatibility/2006'));
      return { kind: 'group', frame, children: items, childFrame: childFrameOf(transform, frame), ungroupable,
        ...await groupStyle(properties, ctx) };
    }
    if (object.localName === 'graphicFrame') {
      if (decorations && placeholder(object)) return;
      const data = child(child(object, 'graphic'), 'graphicData');
      const ph = placeholder(object);
      const layout = ph && matchingPlaceholder(ctx.layout, ph, true);
      const master = ph && matchingPlaceholder(ctx.master, layout ? placeholder(layout) ?? ph : ph, false);
      const frame = frameOf(child(object, 'xfrm'), child(child(layout, 'spPr'), 'xfrm'), child(child(master, 'spPr'), 'xfrm'));
      const table = child(data, 'tbl');
      const chart = child(data, 'chart');
      const diagram = child(data, 'relIds');
      const graphic = frame.width > 0 && frame.height > 0 && (table ? await readTable(table, frame, ctx)
        : chart ? await readChart(chart, frame, ctx.pack, ctx.part, ctx.theme, ctx.onUnsupported)
          : diagram ? await readDiagram(diagram, frame, ctx, depth) : undefined);
      if (graphic) return graphic;
      ctx.onUnsupported();
      return;
    }
    if (!['sp', 'cxnSp', 'pic'].includes(object.localName)) {
      if (object.localName === 'contentPart') ctx.onUnsupported();
      return;
    }
    const ph = placeholder(object);
    if (decorations && ph) return;
    const layoutShape = ph && matchingPlaceholder(ctx.layout, ph, true);
    const masterShape = ph && matchingPlaceholder(ctx.master, layoutShape ? placeholder(layoutShape) ?? ph : ph, false);
    const inherited = [layoutShape, masterShape].filter((shape): shape is Element => Boolean(shape));
    const propertySources = [
      { node: child(object, 'spPr'), part: ctx.part },
      { node: child(layoutShape, 'spPr'), part: ctx.layoutPart },
      { node: child(masterShape, 'spPr'), part: ctx.masterPart },
    ];
    const properties = propertySources.map(({ node }) => node);
    const transforms = properties.map((node) => child(node, 'xfrm'));
    if (!transforms.some(Boolean)) { ctx.onUnsupported(); return; }
    const frame = frameOf(...transforms);
    const styles = [object, ...inherited].map((shape) => child(shape, 'style'));
    const styleRef = (kind: string) => styles.map((style) => child(style, kind)).find(Boolean);
    const effects = readEffects(properties, styleRef('effectRef'), ctx.theme);
    const preset = properties.map((node) => child(node, 'prstGeom') ?? child(node, 'custGeom')).find(Boolean);
    const geometry = attr(preset, 'prst');
    const adjustments = Object.fromEntries(children(child(preset, 'avLst'), 'gd').flatMap((guide) => {
      const name = attr(guide, 'name');
      const value = /^val\s+(-?\d+)$/.exec(attr(guide, 'fmla') ?? '');
      return name && value ? [[name, Number(value[1])]] : [];
    }));
    if (object.localName === 'pic') {
      const fillNode = child(object, 'blipFill');
      const fill = fillNode && await readImageFill(fillNode, ctx.pack, ctx.part);
      if (!fill) { ctx.onUnsupported(); return; }
      return { kind: 'picture', frame, fill, effects, geometry: geometry ?? (preset ? 'custom' : 'rect'), adjustments };
    }
    const custom = preset?.localName === 'custGeom' ? readCustomGeometry(preset, frame) : undefined;
    const unsupportedGeometry = (geometry !== undefined && !supportedGeometry.has(geometry)) || (custom !== undefined && !custom.paths.length);
    if (unsupportedGeometry || custom?.incomplete) ctx.onUnsupported();
    const directFill = propertySources.map(({ node, part }) => ({ node: drawingFillNode(node), part })).find(({ node }) => node);
    const inheritFill = !unsupportedGeometry && directFill?.node?.localName === 'grpFill';
    const fill = unsupportedGeometry || inheritFill ? undefined
      : await readFill(directFill?.node, styleRef('fillRef'), directFill?.part ?? ctx.part, ctx);
    const stroke = unsupportedGeometry ? undefined : readStroke(properties.map((node) => child(node, 'ln')), styleRef('lnRef'), ctx.theme);
    const type = attr(ph, 'type') ?? (layoutShape && attr(placeholder(layoutShape), 'type')) ?? 'obj';
    const styleKind = ph && !isFooter(type) ? titleTypes.has(type) ? 'titleStyle' : 'bodyStyle' : 'otherStyle';
    const text = child(object, 'txBody');
    const stylesForText = [child(child(ctx.master, 'txStyles'), styleKind), ctx.defaults];
    const promptBody = layoutShape && isTrue(attr(placeholder(layoutShape), 'hasCustomPrompt'))
      ? child(layoutShape, 'txBody') : undefined;
    const prompt = promptBody && readText(promptBody, masterShape ? [masterShape] : [], stylesForText, ctx.theme,
      { fontReference: styleRef('fontRef') });
    const links = child(child(object, 'nvCxnSpPr'), 'cNvCxnSpPr');
    const attachment = (name: string) => {
      const link = child(links, name);
      const target = attr(link, 'id');
      return target ? { target, site: number(link, 'idx') } : undefined;
    };
    const connector = object.localName === 'cxnSp' && (!geometry || /^(line(Inv)?|straightConnector1|(?:bent|curved)Connector[2-5])$/.test(geometry)) && !custom
      ? { start: attachment('stCxn'), end: attachment('endCxn') } : undefined;
    return { kind: 'shape', frame, connector, geometry: geometry ?? (object.localName === 'cxnSp' ? 'line' : 'rect'), fill, inheritFill, stroke, adjustments, effects,
      customGeometry: custom?.paths.length && parentPath !== undefined ? preset : undefined,
      paths: custom?.paths, textBounds: custom?.textBounds, textTransform: text && shapeTextTransform(child(object, 'txXfrm'), frame),
      editableText: type !== 'pic' && object.localName === 'sp' && Boolean(text) && !text?.getElementsByTagNameNS('*', 'fld').length,
      prompt, text: text && readText(text, inherited, stylesForText, ctx.theme,
        { fontReference: styleRef('fontRef'), includeEmpty: parentPath !== undefined,
          resolveLevels: !!ph && (type === 'body' || type === 'obj') && parentPath !== undefined }) };
  }));
  result.forEach((object, index) => {
    if (!object || Array.isArray(object)) return;
    const info = child(nodes[index].firstElementChild ?? undefined, 'cNvPr');
    if (isTrue(attr(info, 'hidden'))) object.hidden = true;
    const layer = info?.getElementsByTagNameNS('urn:owloffice:slide:layer', 'layer')[0];
    if (isTrue(attr(layer, 'locked'))) object.locked = true;
    if (layer && attr(layer, 'renamed') === '1') object.layerName = attr(info, 'name');
  });
  if (parentPath !== undefined) {
    result.forEach((object, index) => {
      if (!object) return;
      const path = pathFor(index);
      if (Array.isArray(object)) {
        for (const item of object) item.origin = { path, readOnly: true };
      } else {
        const node = nodes[index];
        const nonVisual = node.firstElementChild ?? undefined;
        const ph = placeholder(node);
        if (ph) object.placeholder = { role: attr(ph, 'type') ?? 'obj', index: number(ph, 'idx') };
        const noGroup = Boolean(ph) ||
          Array.from(nonVisual?.getElementsByTagNameNS('*', '*') ?? []).some((property) => isTrue(attr(property, 'noGrp')));
        object.linkKey = attr(child(nonVisual, 'cNvPr'), 'id');
        object.origin = { path, noGroup };
        object.name = attr(child(nonVisual, 'cNvPr'), 'name');
      }
    });
  }
  return result.flatMap((object) => object ?? []);
}

export interface PptxSlideSource {
  part: string;
  relationship: string;
  original: Slide;
}

export interface SlideLayout extends Slide {
  part: string;
  masterPart: string;
  masterName: string;
  reservedIndices: number[];
  footerSlots?: SlideObject[];
  disabledFooters?: string[];
  type: string;
}

export interface PptxSource {
  /** Binary PowerPoint source. Slide parts are decimal persist IDs. */
  legacy?: { presets: ReadonlySet<string> };
  firstNumber?: number;
  themeParts: string[];
  layouts: SlideLayout[];
  data: ArrayBuffer;
  mainPart: string;
  slides: PptxSlideSource[];
  blankLayout?: string;
  masterPart?: string;
}

async function readSlide(pack: PptxPackage, part: string, index: number, mainPart: string, defaults: Element | undefined,
  tableStyles: TableStyles | undefined, template?: Element): Promise<Slide> {
  const slide = template ?? await pack.xml(part);
  if (slide?.localName !== 'sld') throw new Error(t("无法读取第 {0} 张幻灯片。", index + 1));
  const layoutPart = template ? part : await pack.related(part, 'slideLayout');
  const layout = layoutPart ? await pack.xml(layoutPart) : undefined;
  const masterPart = layoutPart ? await pack.related(layoutPart, 'slideMaster') : undefined;
  const master = masterPart ? await pack.xml(masterPart) : undefined;
  const themePart = await pack.related(masterPart ?? mainPart, 'theme');
  const themePaths = await Promise.all([themePart, layoutPart && pack.related(layoutPart, 'themeOverride'), !template && pack.related(part, 'themeOverride')]);
  const themeParts = await Promise.all(themePaths.flatMap((themePath) => themePath ? [pack.xml(themePath).then((root) =>
    root ? [{ root, part: themePath }] : [])] : []));
  const theme = readTheme(themeParts.flat(), master, layout, slide);
  const content = child(slide, 'cSld');
  const tree = child(content, 'spTree');
  const backgroundSources = [{ root: slide, part }, { root: layout, part: layoutPart }, { root: master, part: masterPart }];
  const backgroundSource = backgroundSources.find((source) => child(child(source.root, 'cSld'), 'bg'));
  const backgroundNode = child(child(backgroundSource?.root, 'cSld'), 'bg');
  let omitted = 0;
  const ctx: ReadContext = { pack, part, theme, layout, layoutPart, master, masterPart, defaults, tableStyles,
    onUnsupported: () => { omitted++; } };
  const background = await readFill(drawingFillNode(child(backgroundNode, 'bgPr')), child(backgroundNode, 'bgRef'), backgroundSource?.part ?? part, ctx);
  const hideMaster = ['0', 'false'].includes(attr(slide, 'showMasterSp') ?? '');
  const showMaster = !['0', 'false'].includes(attr(layout, 'showMasterSp') ?? '');
  const layers = await Promise.all([
    masterPart && showMaster ? readObjects(child(child(master, 'cSld'), 'spTree'), { ...ctx, part: masterPart }, true) : [],
    layoutPart ? readObjects(child(child(layout, 'cSld'), 'spTree'), { ...ctx, part: layoutPart }, true, 0, template ? '' : undefined) : [],
    readObjects(tree, ctx, false, 0, ''),
  ]);
  const titleShape = children(tree, 'sp').find((shape) => titleTypes.has(attr(placeholder(shape), 'type') ?? ''));
  const title = titleShape && Array.from(titleShape.getElementsByTagNameNS('*', 't')).map((node) => node.textContent).join(' ').trim();
  const hidden = ['0', 'false'].includes(attr(slide, 'show') ?? '');
  return { name: attr(content, 'name') || title || t("幻灯片 {0}", index + 1), hidden, background,
    layoutPart, customBackground: Boolean(child(content, 'bg')), hideMaster,
    fontPalette: themeFontPalette(theme), masterObjects: layers[0], layoutObjects: layers[1], objects: layers[2], omitted };
}

// Resolve empty placeholders through the normal slide → layout → master cascade.
// Only explicitly enabled footer fields become content on newly created slides.
function layoutSkeleton(layout: Element) {
  const doc = layout.ownerDocument;
  const ns = layout.namespaceURI;
  const slide = doc.createElementNS(ns, 'p:sld');
  const content = slide.appendChild(doc.createElementNS(ns, 'p:cSld'));
  const tree = content.appendChild(doc.createElementNS(ns, 'p:spTree'));
  const paths: string[] = [], reservedIndices: number[] = [];
  const nodes = Array.from(child(child(layout, 'cSld'), 'spTree')?.children ?? []);
  for (const [index, shape] of nodes.entries()) {
    const ph = placeholder(shape);
    if (ph) reservedIndices.push(number(ph, 'idx'));
    if (shape.localName !== 'sp') continue;
    const role = attr(ph, 'type') ?? 'obj';
    if (ph && isFooter(role) && isTrue(attr(child(layout, 'hf'), role))) {
      paths.push(String(index));
      tree.append(shape.cloneNode(true));
      continue;
    }
    if (!ph || !['title', 'ctrTitle', 'subTitle', 'body', 'obj', 'pic'].includes(role)) continue;
    paths.push(String(index));
    const copy = tree.appendChild(shape.cloneNode(false) as Element);
    copy.append(shape.firstElementChild!.cloneNode(true), doc.createElementNS(ns, 'p:spPr'));
    const text = copy.appendChild(doc.createElementNS(ns, 'p:txBody'));
    const drawing = ns?.startsWith('http://purl.') ? 'http://purl.oclc.org/ooxml/drawingml/main'
      : 'http://schemas.openxmlformats.org/drawingml/2006/main';
    for (const name of ['bodyPr', 'lstStyle', 'p']) text.append(doc.createElementNS(drawing, 'a:' + name));
  }
  return { template: slide, paths, reservedIndices };
}

// Resolve the master defaults separately from artwork, layout overrides and sample text.
async function readMasterArtwork(pack: PptxPackage, part: string, defaults?: Element) {
  const master = await pack.xml(part);
  if (master?.localName !== 'sldMaster') throw new Error(t('无法读取当前幻灯片母版。'));
  const themePart = await pack.related(part, 'theme');
  const root = themePart && await pack.xml(themePart);
  const theme = readTheme(themePart && root ? [{ part: themePart, root }] : [], master, undefined);
  const content = child(master, 'cSld');
  const bg = child(content, 'bg');
  let omitted = 0;
  const ctx: ReadContext = { pack, master, masterPart: part, part, theme, onUnsupported: () => { omitted++; } };
  const background = await readFill(drawingFillNode(child(bg, 'bgPr')), child(bg, 'bgRef'), part, ctx);
  const objects = await readObjects(child(content, 'spTree'), ctx, true, 0, '');
  const bodyLevels = readText(undefined, [], [child(child(master, 'txStyles'), 'bodyStyle'), defaults], theme,
    { includeEmpty: true, resolveLevels: true })!.levels;
  const masterTheme = themePart && root ? readMasterTheme(themePart, root, theme) : undefined;
  return { fontPalette: themeFontPalette(theme), background, customBackground: !!bg, objects, omitted, bodyLevels, masterTheme };
}

export async function readMasterSource(source: PptxSource, part: string, pages: EditableSlide[]): Promise<PptxSource> {
  const pack = await PptxPackage.open(source.data);
  const slides: PptxSlideSource[] = [];
  const defaults = child(await pack.xml(source.mainPart), 'defaultTextStyle');
  const owners = new Set(source.layouts.map(item => item.masterPart));
  if (source.masterPart) owners.add(source.masterPart);
  owners.add(part);
  for (const owner of owners) {
    const layouts = source.layouts.filter(layout => layout.masterPart === owner);
    const { total, overridden } = masterBackgroundScope(pages, source, owner);
    const master = await readMasterArtwork(pack, owner, defaults);
    const owned = pages.filter(p => layouts.some(l => l.part === (p.layoutPart ?? (!p.source ? source.blankLayout : undefined))));
    const base = readFooters((await pack.xml(owner))!, owned);
    const titles = layouts.filter(l => l.type === 'title');
    base.values.hideTitle = footerRoles.some(key => base.values[key] !== false) && titles.length > 0 && (await Promise.all(titles.map(async l => {
      const flags = child(await pack.xml(l.part), 'hf');
      return footerRoles.every(key => ['0', 'false'].includes(attr(flags, key) ?? ''));
    }))).every(Boolean);
    slides.push({ part: owner, relationship: '', original: {
      ...master, name: layouts[0]?.masterName ?? t('幻灯片母版'),
      design: { kind: 'master', owner, uses: total, overrides: overridden, footers: base.values, footerBoxes: base.boxes },
    } });
    for (const layout of layouts) {
      const linked = pages.filter(page => (page.layoutPart ?? (!page.source ? source.blankLayout : undefined)) === layout.part);
      const footer = readFooters((await pack.xml(layout.part))!, linked);
      // Only the layout editor exposes the prompt as inline-editable text.
      const slots = layout.objects.map(slot => slot.kind === 'shape'
        ? { ...slot, editableText: true, text: slot.prompt ?? slot.text, name: placeholderName(slot.placeholder!) }
        : slot);
      const objects = [...layout.layoutObjects ?? [], ...slots].sort((a, b) => Number(a.origin?.path) - Number(b.origin?.path));
      const occupied = linked.flatMap(page => page.objects.flatMap(o => o.placeholder ? [o.placeholder.index] : []));
      slides.push({ part: layout.part, relationship: '', original: {
        name: layoutName(layout), fontPalette: layout.fontPalette, hideMaster: layout.hideMaster,
        background: layout.customBackground ? layout.background : master.background, customBackground: layout.customBackground,
        masterObjects: master.objects, objects, omitted: layout.omitted,
        design: { kind: 'layout', owner, uses: linked.length, overrides: linked.filter(p => p.customBackground).length,
          footers: footer.values, titleLayout: layout.type === 'title', layoutType: layout.type, footerBoxes: footer.boxes,
          reservedIndices: [...new Set([...layout.reservedIndices, ...occupied])] },
      } });
    }
  }
  return { data: source.data, mainPart: source.mainPart, layouts: [], themeParts: [], slides };
}

export async function readPptxDocument(data: ArrayBuffer): Promise<{ presentation: Presentation; source: PptxSource }> {
  const pack = await PptxPackage.open(data);
  const mainPart = await pack.related('', 'officeDocument') ?? 'ppt/presentation.xml';
  const presentation = await pack.xml(mainPart);
  if (presentation?.localName !== 'presentation') throw new Error(t('文件中没有可读取的 PowerPoint 演示文稿。'));
  const size = child(presentation, 'sldSz');
  const width = emu(number(size, 'cx', 12192000));
  const height = emu(number(size, 'cy', 6858000));
  if (width <= 0 || height <= 0) throw new Error(t('幻灯片尺寸无效。'));
  const ids = children(child(presentation, 'sldIdLst'), 'sldId');
  if (!ids.length) throw new Error(t('这份演示文稿没有幻灯片。'));
  const relationships = await pack.relationships(mainPart);
  const tableStylesPart = await pack.related(mainPart, 'tableStyles');
  const tableStylesRoot = tableStylesPart ? await pack.xml(tableStylesPart) : undefined;
  const tableStyles = tableStylesRoot && tableStylesPart ? { root: tableStylesRoot, part: tableStylesPart } : undefined;
  const defaults = child(presentation, 'defaultTextStyle');
  const sections = new Map<string, SlideSection>();
  const sectionList = presentation.getElementsByTagNameNS('http://schemas.microsoft.com/office/powerpoint/2010/main', 'sectionLst')[0];
  for (const node of children(sectionList, 'section')) {
    const id = attr(node, 'id');
    if (!id) continue;
    const section = { id, name: attr(node, 'name') || t('未命名节') };
    for (const entry of children(child(node, 'sldIdLst'), 'sldId')) sections.set(attr(entry, 'id') ?? '', section);
  }
  const firstNumber = number(presentation, 'firstSlideNum', 1);
  const slides = await Promise.all(ids.map(async (node, index): Promise<PptxSlideSource> => {
    const relationship = relationshipId(node) ?? '';
    const part = relationships.get(relationship)?.target;
    if (!part) throw new Error(t("缺少第 {0} 张幻灯片的数据。", index + 1));
    const original = refreshFields(await readSlide(pack, part, index, mainPart, defaults, tableStyles), firstNumber + index);
    await readReview(pack, mainPart, part, original);
    original.section = sections.get(attr(node, 'id') ?? '');
    return { part, relationship, original };
  }));
  const firstLayout = await pack.related(slides[0].part, 'slideLayout');
  const masterPart = firstLayout && await pack.related(firstLayout, 'slideMaster') || await pack.related(mainPart, 'slideMaster');
  const orderedMasters = children(child(presentation, 'sldMasterIdLst'), 'sldMasterId').flatMap(node => {
    const link = relationships.get(relationshipId(node) ?? '');
    return link?.type === 'slideMaster' ? [link.target] : [];
  });
  const masters = new Set([...orderedMasters, ...[...relationships.values()]
    .filter(item => item.type === 'slideMaster').map(item => item.target)]);
  if (masterPart) masters.add(masterPart);
  const layouts: SlideLayout[] = [];
  const themeParts = new Set<string>();
  for (const master of masters) {
    const root = await pack.xml(master);
    const relations = await pack.relationships(master);
    const themePart = await pack.related(master, 'theme');
    const theme = themePart && await pack.xml(themePart);
    if (themePart && theme) themeParts.add(themePart);
    const masterName = attr(child(root, 'cSld'), 'name') || (theme && attr(theme, 'name')) || t('母版');
    const ordered = children(child(root, 'sldLayoutIdLst'), 'sldLayoutId').map(item => relationshipId(item) ?? '');
    for (const id of new Set([...ordered, ...relations.keys()])) {
      const relation = relations.get(id);
      if (relation?.type !== 'slideLayout') continue;
      const part = relation.target;
      const layout = await pack.xml(part);
      if (!layout || layout.localName !== 'sldLayout') continue;
      const type = attr(layout, 'type') ?? 'cust';
      const name = attr(child(layout, 'cSld'), 'name') || attr(layout, 'matchingName') || t('自定义版式');
      try {
        const { template, paths, reservedIndices } = layoutSkeleton(layout);
        const slide = await readSlide(pack, part, 0, mainPart, defaults, tableStyles, template);
        // Keep footer definitions separate from the editable content placeholders.
        const disabledFooters = footerRoles.filter(key => ['false', '0'].includes(attr(child(layout, 'hf'), key) ?? ''));
        const footerSlots = slide.objects.filter(o => isFooter(o.placeholder?.role));
        const objects = slide.objects.filter(o => !isFooter(o.placeholder?.role)).map(shape => ({
          ...shape, origin: { path: paths[Number(shape.origin!.path)], noGroup: true },
        }));
        layouts.push({ ...slide, part, type, name, masterPart: master, masterName, objects, footerSlots, disabledFooters, reservedIndices,
          hideMaster: ['0', 'false'].includes(attr(layout, 'showMasterSp') ?? ''),
          customBackground: Boolean(child(child(layout, 'cSld'), 'bg')) });
      } catch {
        // An unused damaged layout should not prevent opening the slides.
      }
    }
  }
  const blank = layouts.find(item => item.masterPart === masterPart && item.type === 'blank');
  return { presentation: { width, height, slides: slides.map((slide) => slide.original) },
    source: { data, mainPart, firstNumber, slides, layouts, themeParts: [...themeParts], blankLayout: blank?.part, masterPart } };
}

export async function readPptx(data: ArrayBuffer): Promise<Presentation> {
  return (await readPptxDocument(data)).presentation;
}
