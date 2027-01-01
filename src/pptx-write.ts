import { t } from './i18n';
import { runOverrides, sameList } from './body-levels';
import { prepareLayouts, saveMasterThemes, type MasterDraft } from './master-package';
import { reviewChanged, reviewWriter } from './pptx-review';
import { chartWorkbook, chartXml } from './chart-package';
import type { Chart } from './model';
import { ownersOf } from './table-grid';
import { isConnector, type Connector } from './connectors';
import { writeTheme, type ThemePreset } from './themes';
import JSZip from 'jszip';
import { saveFooters } from './pptx-footer';
import { newGuid, newSection } from './slide-batch';
import { objectText, type EditablePresentation, type EditableSlide, type SlideBackground } from './edit-session';
import { changedRange, formatText, mergeRunStyles, joinText, replaceText, type ParagraphStyle, type RunStyle, type TextEdit, type TextLine } from './edit-text';
import { cssToHex } from './font-colors';
import type { EmbeddedPicture, Frame, Group, Insets, Paragraph, Picture, Shape, SlideObject, Table, TableBorder, TableCell, TextBody, TextStyle } from './model';
import { attr, child, children, number, relationshipId, relationshipPath, resolvePart } from './ooxml';
import type { PptxSource } from './pptx';

import { parseXml, readXml, saveXml, element, namespaceSet, relativeTarget, nextId, addRelationship,
  appendRelationship, createRelationships, override, nextPart, type Namespaces, slideTree, declarations, colorMapping, pptxType } from './pptx-xml';

async function addBlankLayout(zip: JSZip, source: PptxSource, types: Element, directory: string, ns: Namespaces) {
  const masterPart = source.masterPart;
  const master = masterPart && await readXml(zip, masterPart);
  if (!master || !masterPart) throw new Error(t('此文件缺少幻灯片母版，无法保存新增的幻灯片。'));
  const relationsPart = relationshipPath(masterPart);
  const relations = await readXml(zip, relationsPart) ?? createRelationships();
  const part = nextPart(zip, directory + 'slideLayouts/slideLayout');
  const layout = parseXml(`<p:sldLayout ${declarations(ns)} type="blank" preserve="1" showMasterSp="0">
    <p:cSld name="${t('空白')}">${slideTree}</p:cSld>${colorMapping}</p:sldLayout>`);
  const layoutRels = createRelationships();
  addRelationship(layoutRels, part, masterPart, ns.r + '/slideMaster');
  const id = addRelationship(relations, masterPart, part, ns.r + '/slideLayout');
  let list = child(master, 'sldLayoutIdLst');
  if (!list) {
    list = element(master, ns.p, 'p:sldLayoutIdLst');
    master.insertBefore(list, child(master, 'transition') ?? child(master, 'timing') ?? child(master, 'hf')
      ?? child(master, 'txStyles') ?? child(master, 'extLst') ?? null);
  }
  const ids = new Set(children(list, 'sldLayoutId').map((item) => number(item, 'id')));
  const entry = element(list, ns.p, 'p:sldLayoutId', { id: nextId(ids, 0x80000000, 0xffffffff) });
  entry.setAttributeNS(ns.r, 'r:id', id);
  list.append(entry);
  override(types, part, 'slideLayout');
  saveXml(zip, part, layout);
  saveXml(zip, relationshipPath(part), layoutRels);
  saveXml(zip, masterPart, master);
  saveXml(zip, relationsPart, relations);
  return part;
}

function setFrame(node: Element, frame: Frame, ns: Namespaces, changes: { resize?: boolean; rotate?: boolean; flip?: boolean } = {}) {
  const group = node.localName === 'grpSp';
  const graphic = node.localName === 'graphicFrame';
  const props = graphic ? node : child(node, group ? 'grpSpPr' : 'spPr');
  if (!props) throw new Error(t('无法保存该对象的位置。'));
  let transform = child(props, 'xfrm');
  if (!transform) {
    transform = element(props, graphic ? ns.p : ns.a, graphic ? 'p:xfrm' : 'a:xfrm');
    props.insertBefore(transform, graphic ? child(props, 'graphic') ?? null : props.firstChild);
  }
  const pos = child(transform, 'off') ?? transform.insertBefore(element(transform, ns.a, 'a:off'), transform.firstChild);
  pos.setAttribute('x', String(Math.round(frame.x * 9525)));
  pos.setAttribute('y', String(Math.round(frame.y * 9525)));
  const previous = child(transform, 'ext');
  if (changes.resize || !previous) {
    const size = previous ?? element(transform, ns.a, 'a:ext');
    size.setAttribute('cx', String(Math.round(frame.width * 9525)));
    size.setAttribute('cy', String(Math.round(frame.height * 9525)));
    if (!previous) pos.after(size);
  }
  if (changes.rotate || frame.rotation) {
    const units = Math.round(frame.rotation * 10800000 / Math.PI);
    transform.setAttribute('rot', String(((units % 21600000) + 21600000) % 21600000));
  }
  if (changes.flip || frame.flipX) transform.setAttribute('flipH', frame.flipX ? '1' : '0');
  if (changes.flip || frame.flipY) transform.setAttribute('flipV', frame.flipY ? '1' : '0');
}

function resizeTableGrid(node: Element, frame: Frame) {
  const table = child(child(child(node, 'graphic'), 'graphicData'), 'tbl');
  const resize = (entries: Element[], dimension: string, extent: number) => {
    const sizes = entries.map((entry) => Math.max(0, number(entry, dimension)));
    const total = sizes.reduce((sum, size) => sum + size, 0);
    if (!total) return;
    let from = 0, to = 0;
    for (const [index, entry] of entries.entries()) {
      from += sizes[index];
      const end = Math.round(from / total * extent * 9525);
      entry.setAttribute(dimension, String(end - to));
      to = end;
    }
  };
  resize(children(child(table, 'tblGrid'), 'gridCol'), 'w', frame.width);
  resize(children(table, 'tr'), 'h', frame.height);
}

function preserveChildExtent(transform: Element, group: Group, namespace: string) {
  const existing = child(transform, 'chExt');
  if (number(existing, 'cx') && number(existing, 'cy')) return false;
  const extent = existing ?? transform.appendChild(element(transform, namespace, 'a:chExt'));
  if (!number(extent, 'cx')) extent.setAttribute('cx', String(Math.round(group.childFrame.width * 9525)));
  if (!number(extent, 'cy')) extent.setAttribute('cy', String(Math.round(group.childFrame.height * 9525)));
  return true;
}

async function preserveDiagramExtent(zip: JSZip, group: Group, part: string) {
  const diagram = await readXml(zip, part);
  const tree = child(diagram, 'spTree');
  if (!diagram || !tree) return;
  const namespace = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  let props = child(tree, 'grpSpPr');
  if (!props) {
    props = element(tree, tree.namespaceURI!, 'dsp:grpSpPr');
    const nonVisual = child(tree, 'nvGrpSpPr');
    tree.insertBefore(props, nonVisual ? nonVisual.nextSibling : tree.firstChild);
  }
  const transform = child(props, 'xfrm') ?? props.insertBefore(element(props, namespace, 'a:xfrm'), props.firstChild);
  if (preserveChildExtent(transform, group, namespace)) saveXml(zip, part, diagram);
}

function applyRunStyle(props: Element, style: RunStyle, ns: Namespaces, scale = 1) {
  if (style.reset) {
    // Return to the paragraph's inherited defaults without removing links, language or proofing metadata.
    for (const key of ['sz', 'b', 'i', 'u', 'strike', 'baseline', 'cap', 'spc', 'kern', 'normalizeH', 'kumimoji']) {
      props.removeAttribute(key);
    }
    for (const node of Array.from(props.children)) {
      if (fillNodes.has(node.localName) || ['ln', 'highlight', 'latin', 'ea', 'cs', 'sym', 'uLnTx', 'uLn', 'uFillTx',
        'uFill', 'effectLst', 'effectDag'].includes(node.localName)) node.remove();
    }
  }
  if (style.size !== undefined) props.setAttribute('sz', String(Math.min(400000, Math.max(100, Math.round(style.size * 75 / scale)))));
  if (style.bold !== undefined) props.setAttribute('b', style.bold ? '1' : '0');
  if (style.italic !== undefined) props.setAttribute('i', style.italic ? '1' : '0');
  if (style.underline !== undefined) props.setAttribute('u', style.underline ? 'sng' : 'none');
  if (style.strike !== undefined) props.setAttribute('strike', style.strike ? 'sngStrike' : 'noStrike');
  if (style.baseline !== undefined) props.setAttribute('baseline', String(Math.round(style.baseline * 100000)));
  if (style.spacing !== undefined) props.setAttribute('spc', String(Math.round(style.spacing * 75 / scale)));
  if (style.kerning !== undefined) props.setAttribute('kern', String(Math.round(style.kerning * 75 / scale)));
  if (style.caps !== undefined) props.setAttribute('cap', style.caps);
  if (style.highlight !== undefined) {
    child(props, 'highlight')?.remove();
    const color = cssToHex(style.highlight ?? undefined);
    if (color) {
      const highlight = element(props, ns.a, 'a:highlight');
      highlight.append(element(highlight, ns.a, 'a:srgbClr', { val: color.slice(1) }));
      const after = Array.from(props.children).find(item =>
        ['uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'].includes(item.localName));
      props.insertBefore(highlight, after ?? null);
    }
  }
  if (style.color !== undefined) {
    const fill = element(props, ns.a, 'a:solidFill');
    const scheme = style.colorScheme;
    if (scheme) {
      const color = fill.appendChild(element(fill, ns.a, 'a:schemeClr', { val: scheme.slot }));
      if (scheme.shade) {
        color.append(element(color, ns.a, 'a:lumMod', { val: Math.round((1 - Math.abs(scheme.shade)) * 100000) }));
        if (scheme.shade > 0) color.append(element(color, ns.a, 'a:lumOff', { val: Math.round(scheme.shade * 100000) }));
      }
    } else fill.append(element(fill, ns.a, 'a:srgbClr', { val: (cssToHex(style.color) ?? '#000000').slice(1) }));
    for (const node of Array.from(props.children)) {
      if (['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(node.localName)) node.remove();
    }
    props.insertBefore(fill, Array.from(props.children).find((node) => node.localName !== 'ln') ?? null);
  }
  for (const [tag, face, after] of [
    ['latin', style.fontRef ?? style.font, ['ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']],
    ['ea', style.eastAsianRef ?? style.eastAsianFont, ['cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']],
    ['cs', style.fontRef?.replace('-lt', '-cs') ?? style.font, ['sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']],
  ] as const) {
    if (face === undefined) continue;
    const font = child(props, tag) ?? props.insertBefore(element(props, ns.a, `a:${tag}`),
      Array.from(props.children).find((node) => (after as readonly string[]).includes(node.localName)) ?? null);
    font.setAttribute('typeface', face);
  }
}

function writeList(props: Element, paragraph: Paragraph, ns: Namespaces, replaceMarker: boolean) {
  props.setAttribute('lvl', String(paragraph.level ?? 0));
  props.setAttribute('marL', String(Math.round(paragraph.indent * 9525)));
  props.setAttribute('indent', String(Math.round(paragraph.firstLineIndent * 9525)));
  const marker = paragraph.list;
  if (marker?.kind === 'image') return;
  // Explicit list changes reset custom marker fonts. A level change retains their styling.
  for (const item of Array.from(props.children)) {
    if (replaceMarker ? item.localName.startsWith('bu') : ['buNone', 'buChar', 'buAutoNum', 'buBlip'].includes(item.localName)) item.remove();
  }
  const after = Array.from(props.children).find(item => ['tabLst', 'defRPr', 'extLst'].includes(item.localName)) ?? null;
  if (marker && replaceMarker) {
    for (const tag of ['buClrTx', 'buSzTx', 'buFontTx']) props.insertBefore(element(props, ns.a, 'a:' + tag), after);
  }
  const node = marker?.kind === 'number' ? element(props, ns.a, 'a:buAutoNum', { type: marker.type })
    : marker?.kind === 'bullet' ? element(props, ns.a, 'a:buChar', { char: marker.char }) : element(props, ns.a, 'a:buNone');
  if (marker?.kind === 'number' && marker.restart) node.setAttribute('startAt', String(marker.start ?? 1));
  props.insertBefore(node, after);
}

function writeBodyLevels(master: Element, original: Paragraph[], levels: Paragraph[], ns: Namespaces) {
  if (levels.every((level, index) => level === original[index])) return;
  const styles = child(master, 'txStyles') ?? master.insertBefore(element(master, ns.p, 'p:txStyles'), child(master, 'extLst') ?? null);
  const body = child(styles, 'bodyStyle') ?? styles.insertBefore(element(styles, ns.p, 'p:bodyStyle'),
    child(styles, 'otherStyle') ?? child(styles, 'extLst') ?? null);
  levels.forEach((level, i) => {
    const old = original[i];
    if (level === old) return;
    const tag = `lvl${i + 1}pPr`;
    const after = Array.from(body.children).find(c => c.localName === 'extLst' ||
      Number(/^lvl([1-9])pPr$/.exec(c.localName)?.[1]) > i + 1);
    const props = child(body, tag) ?? body.insertBefore(element(body, ns.a, 'a:' + tag), after ?? null);
    if (!sameList(old.list, level.list)) {
      writeList(props, level, ns, true);
      props.removeAttribute('lvl');
    }
    if (level.indent !== old.indent) props.setAttribute('marL', String(Math.round(level.indent * 9525)));
    if (level.firstLineIndent !== old.firstLineIndent) props.setAttribute('indent', String(Math.round(level.firstLineIndent * 9525)));
    const patch = runOverrides(old.style, level.style);
    if (Object.keys(patch).length) {
      const defaults = child(props, 'defRPr') ?? props.insertBefore(element(props, ns.a, 'a:defRPr'), child(props, 'extLst') ?? null);
      applyRunStyle(defaults, patch, ns);
    }
  });
}

function applyParagraphStyle(props: Element, style: ParagraphStyle, ns: Namespaces, reduction = 0) {
  const alignments: Partial<Record<NonNullable<ParagraphStyle['align']>, string>> = { left: 'l', center: 'ctr', right: 'r', justify: 'just', distributed: 'dist' };
  if (style.align && alignments[style.align]) props.setAttribute('algn', alignments[style.align]!);
  for (const [tag, value] of [['spcBef', style.before], ['spcAft', style.after]] as const) {
    if (value === undefined) continue;
    const spacing = child(props, tag) ?? element(props, ns.a, 'a:' + tag);
    if (!spacing.parentNode) {
      const after = Array.from(props.children).find(node => node.localName !== 'lnSpc' && (tag === 'spcBef' || node.localName !== 'spcBef'));
      props.insertBefore(spacing, after ?? null);
    }
    spacing.replaceChildren(element(spacing, ns.a, 'a:spcPts', { val: Math.round(value * 75) }));
  }
  if (style.lineSpacing) {
    const spacing = child(props, 'lnSpc') ?? props.insertBefore(element(props, ns.a, 'a:lnSpc'), props.firstChild);
    const { value, relative } = style.lineSpacing;
    spacing.replaceChildren(element(spacing, ns.a, relative ? 'a:spcPct' : 'a:spcPts',
      { val: Math.round(relative ? (value + reduction) * 100000 : value * 75) }));
  }
}

interface XmlRun { node?: Element; patch?: RunStyle }
interface XmlParagraph { node?: Element; patch?: ParagraphStyle; defaults?: RunStyle }

function writeBodyLayout(body: Element, metrics: TextBody, ns: Namespaces, original?: TextBody) {
  const props = child(body, 'bodyPr') ?? body.insertBefore(element(body, ns.a, 'a:bodyPr'), body.firstChild);
  if (original && metrics.wrap !== original.wrap) props.setAttribute('wrap', metrics.wrap ? 'square' : 'none');
  if (metrics.direction !== original?.direction) props.setAttribute('vert', metrics.direction ?? 'horz');
  if (metrics.anchor !== original?.anchor) props.setAttribute('anchor', metrics.anchor);
  if (metrics.columns !== original?.columns) props.setAttribute('numCol', String(metrics.columns ?? 1));
  if (metrics.columnGap !== original?.columnGap) props.setAttribute('spcCol', String(Math.round((metrics.columnGap ?? 0) * 9525)));
}

function setText(body: Element, value: string, ns: Namespaces, metrics: TextBody | undefined, edits?: readonly TextEdit[]) {
  const originals = children(body, 'p');
  const lines: TextLine<XmlParagraph, XmlRun>[] = originals.map((source) => ({
    source: { node: source },
    runs: Array.from(source.children).flatMap((node) => {
      const text = node.localName === 'br' ? '\n' : child(node, 't')?.textContent;
      return text ? [{ text, format: { node }, softBreak: node.localName === 'br' }] : [];
    }),
  }));
  const previous = joinText(lines);
  if (previous === value && !edits?.length) return;
  const patchRun = (base: XmlRun | undefined, patch: RunStyle): XmlRun => ({ ...base, patch: mergeRunStyles(base?.patch, patch) });
  const next = (edits?.length ? edits : [changedRange(previous, value)]).reduce((result, edit) => 'text' in edit
    ? replaceText(result, edit, patchRun)
    : formatText(result, edit, patchRun, (source, { run, paragraph }) => ({
      ...source, patch: paragraph ? { ...source?.patch, ...paragraph } : source?.patch,
      defaults: run ? mergeRunStyles(source?.defaults, run) : source?.defaults,
    })), lines);
  const insertionPoint = originals[0] ?? child(body, 'extLst') ?? null;
  for (const [index, { source, runs }] of next.entries()) {
    const p = source?.node ? source.node.cloneNode(false) as Element : element(body, ns.a, 'a:p');
    const props = child(source?.node, 'pPr');
    const end = child(source?.node, 'endParaRPr');
    if (props || source?.patch) {
      const pPr = p.appendChild(props ? props.cloneNode(true) as Element : element(p, ns.a, 'a:pPr'));
      const patch = source?.patch;
      if (patch) applyParagraphStyle(pPr, patch, ns, metrics?.lineReduction);
      const paragraph = metrics?.paragraphs[index];
      if (paragraph && (patch?.list !== undefined || patch?.indentStep)) {
        if (metrics?.levels && patch.list === undefined) pPr.setAttribute('lvl', String(paragraph.level ?? 0));
        else writeList(pPr, paragraph, ns, patch.list !== undefined);
      } else if (index && next[index - 1].source === source) {
        child(pPr, 'buAutoNum')?.removeAttribute('startAt');
      }
    }
    for (const { text, format, softBreak } of runs) {
      const tag = softBreak ? 'br' : 'r';
      const node = format?.node;
      const field = node?.localName === 'fld' && child(node, 't')?.textContent === text;
      const run = node && (node.localName === tag || field) ? node.cloneNode(true) as Element : element(p, ns.a, `a:${tag}`);
      let rPr = child(run, 'rPr');
      if (!rPr) {
        const runProps = child(node, 'rPr') ?? (!node ? end : undefined);
        if (runProps) {
          rPr = element(run, ns.a, 'a:rPr');
          for (const attribute of runProps.attributes) rPr.setAttributeNS(attribute.namespaceURI, attribute.name, attribute.value);
          for (const node of runProps.childNodes) rPr.append(node.cloneNode(true));
          run.prepend(rPr);
        }
      }
      if (format?.patch || (!node && source?.defaults)) {
        rPr ??= run.insertBefore(element(run, ns.a, 'a:rPr'), run.firstChild);
        applyRunStyle(rPr, mergeRunStyles(!node ? source?.defaults : undefined, format?.patch ?? {}), ns, metrics?.fontScale);
      }
      if (!softBreak) {
        const t = child(run, 't') ?? run.appendChild(element(run, ns.a, 'a:t'));
        t.textContent = text;
      }
      p.append(run);
    }
    if (end || source?.defaults) {
      const endProps = p.appendChild(end ? end.cloneNode(true) as Element : element(p, ns.a, 'a:endParaRPr'));
      if (source?.defaults) applyRunStyle(endProps, source.defaults, ns, metrics?.fontScale);
    }
    body.insertBefore(p, insertionPoint);
  }
  originals.forEach((entry) => entry.remove());
}

const fillNodes = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);
const shapeEffects = new Set(['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst']);

function writePaint(parent: Element, color: string | undefined, ns: Namespaces) {
  const after = Array.from(parent.children).find((node) => node.localName === 'ln' || shapeEffects.has(node.localName));
  for (const node of Array.from(parent.children)) if (fillNodes.has(node.localName)) node.remove();
  const paint = element(parent, ns.a, color ? 'a:solidFill' : 'a:noFill');
  if (color) paint.append(element(paint, ns.a, 'a:srgbClr', { val: (cssToHex(color) ?? '#000000').slice(1) }));
  parent.insertBefore(paint, parent.localName === 'ln' ? parent.firstChild : after ?? null);
}

function writeShapePaint(node: Element, shape: Shape, ns: Namespaces, fill: boolean, outline: boolean) {
  const props = child(node, 'spPr');
  if (!props) return;
  if (fill) writePaint(props, shape.fill?.kind === 'solid' ? shape.fill.color : undefined, ns);
  if (!outline) return;
  const line = child(props, 'ln') ?? props.insertBefore(element(props, ns.a, 'a:ln'),
    Array.from(props.children).find((item) => shapeEffects.has(item.localName)) ?? null);
  if (shape.stroke) {
    line.setAttribute('w', String(Math.round(shape.stroke.width * 9525)));
    line.setAttribute('cap', shape.stroke.cap === 'round' ? 'rnd' : shape.stroke.cap === 'square' ? 'sq' : 'flat');
  }
  writePaint(line, shape.stroke?.color, ns);
}

function writePlaceholder(node: Element, object: SlideObject, ns: Namespaces) {
  const props = child(node.firstElementChild ?? undefined, 'nvPr');
  if (!props) return;
  const current = child(props, 'ph');
  if (!object.placeholder) {
    current?.remove();
    return;
  }
  const ph = current ?? props.insertBefore(element(props, ns.p, 'p:ph'), props.firstChild);
  ph.setAttribute('type', object.placeholder.role);
  ph.setAttribute('idx', String(object.placeholder.index));
}

function makeConnector(tree: Element, line: Connector, id: number, ns: Namespaces) {
  const raw = parseXml(`<p:cxnSp ${declarations(ns)}><p:nvCxnSpPr>
    <p:cNvPr id="${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
    <p:spPr><a:prstGeom><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>`);
  const node = tree.ownerDocument.importNode(raw, true);
  child(child(node, 'nvCxnSpPr'), 'cNvPr')!.setAttribute('name', line.name ?? t('连接符'));
  const props = child(node, 'spPr')!;
  child(props, 'prstGeom')!.setAttribute('prst', line.geometry);
  setFrame(node, line.frame, ns);
  writeShapePaint(node, line, ns, false, true);
  const outline = child(props, 'ln')!;
  if (line.stroke?.end) outline.append(element(outline, ns.a, 'a:tailEnd', { type: line.stroke.end.type }));
  return node;
}

function markLayoutPrompt(node: Element, shape: Shape) {
  const ph = child(child(child(node, 'nvSpPr'), 'nvPr'), 'ph');
  if (!ph) return;
  if (objectText(shape).trim()) ph.setAttribute('hasCustomPrompt', '1');
  else ph.removeAttribute('hasCustomPrompt');
}

function makeShape(tree: Element, shape: Shape & SlideObject, id: number, ns: Namespaces, layout: boolean) {
  const raw = parseXml(`<p:sp ${declarations(ns)}><p:nvSpPr><p:cNvPr id="${id}"/>
    <p:cNvSpPr${shape.textBox ? ' txBox="1"' : ''}/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom><a:avLst/></a:prstGeom>
    </p:spPr><p:txBody><a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr><a:lstStyle/></p:txBody></p:sp>`);
  const node = tree.ownerDocument.importNode(raw, true);
  child(child(node, 'nvSpPr'), 'cNvPr')!.setAttribute('name', shape.name ?? t("文本框 {0}", id));
  if (shape.placeholder) writePlaceholder(node, shape, ns);
  child(child(node, 'spPr'), 'prstGeom')!.setAttribute('prst', shape.geometry);
  writeShapePaint(node, shape, ns, true, true);
  // Newly inserted footers should still follow subsequent layout and master moves.
  if (shape.frame !== shape.placeholder?.inheritedFrame) setFrame(node, shape.frame, ns);
  const body = child(node, 'txBody')!;
  const slot = layout && !!shape.placeholder;
  if (slot) markLayoutPrompt(node, shape);
  writeNewText(body, shape.text, ns, slot, !layout && !!shape.placeholder);
  return node;
}

function writeNewText(body: Element, textBody: TextBody | undefined, ns: Namespaces, layoutSlot = false, inherit = false) {
  if (textBody) writeBodyLayout(body, textBody, ns);
  for (const paragraph of textBody?.paragraphs ?? []) {
    const p = body.appendChild(element(body, ns.a, 'a:p'));
    const pPr = p.appendChild(element(p, ns.a, 'a:pPr'));
    const base = inherit ? textBody?.levels?.[paragraph.level ?? 0] : undefined;
    if (base) {
      pPr.setAttribute('lvl', String(paragraph.level ?? 0));
      applyParagraphStyle(pPr, {
        align: paragraph.align !== base.align ? paragraph.align : undefined,
        before: paragraph.before !== base.before ? paragraph.before : undefined,
        after: paragraph.after !== base.after ? paragraph.after : undefined,
        lineSpacing: paragraph.lineSpacing?.value !== base.lineSpacing?.value ||
          paragraph.lineSpacing?.relative !== base.lineSpacing?.relative ? paragraph.lineSpacing : undefined,
      }, ns);
      if (!sameList(paragraph.list, base.list) || paragraph.indent !== base.indent ||
        paragraph.firstLineIndent !== base.firstLineIndent) writeList(pPr, paragraph, ns, true);
    } else {
      applyParagraphStyle(pPr, paragraph, ns);
      // Unmarked prompt paragraphs otherwise inherit bullets from the master body style.
      if (layoutSlot || paragraph.list !== undefined || paragraph.indent || paragraph.level) writeList(pPr, paragraph, ns, true);
    }
    const overrides = (style: TextStyle) => base ? runOverrides(base.style, style) : style;
    const defaults = overrides(paragraph.defaultStyle ?? paragraph.style);
    if (Object.keys(defaults).length) applyRunStyle(pPr.appendChild(element(pPr, ns.a, 'a:defRPr')), defaults, ns);
    for (const { text, style, field } of paragraph.runs) {
      const r = p.appendChild(field ? element(p, ns.a, 'a:fld', { id: newGuid(), type: field })
        : element(p, ns.a, text === '\n' ? 'a:br' : 'a:r'));
      const rPr = r.appendChild(element(r, ns.a, 'a:rPr'));
      applyRunStyle(rPr, overrides(style), ns);
      if (text !== '\n') r.appendChild(element(r, ns.a, 'a:t')).textContent = text;
    }
    if (!paragraph.runs.length) applyRunStyle(p.appendChild(element(p, ns.a, 'a:endParaRPr')), overrides(paragraph.style), ns);
  }
  if (!body.getElementsByTagNameNS(ns.a, 'p').length) body.append(element(body, ns.a, 'a:p'));
}

function writeCellLayout(props: Element, text: TextBody, ns: Namespaces, body: Element, previous?: TextBody) {
  if (text.anchor !== previous?.anchor) props.setAttribute('anchor', text.anchor);
  if (text.direction !== previous?.direction) props.setAttribute('vert', text.direction ?? 'horz');
  writeBodyLayout(body, text, ns, previous);
}

function makeChart(tree: Element, chart: Chart & SlideObject, id: number, ns: Namespaces, drawing: DrawingContext) {
  const uri = ns.a.replace(/main$/, 'chart');
  const raw = parseXml(`<p:graphicFrame ${declarations(ns)} xmlns:c="${uri}">
    <p:nvGraphicFramePr><p:cNvPr id="${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <a:graphic><a:graphicData uri="${uri}"><c:chart/></a:graphicData></a:graphic>
  </p:graphicFrame>`);
  const node = tree.ownerDocument.importNode(raw, true);
  child(child(node, 'nvGraphicFramePr'), 'cNvPr')!.setAttribute('name', chart.name ?? t('图表'));
  setFrame(node, chart.frame, ns);
  attachChart(node, chart, ns, drawing);
  return node;
}

function attachChart(node: Element, chart: Chart, ns: Namespaces, drawing: DrawingContext) {
  const ref = child(child(child(node, 'graphic'), 'graphicData'), 'chart');
  if (!ref || chart.editRestriction) throw new Error(t('无法保存此图表的数据。'));
  const id = addRelationship(drawing.relations, drawing.part, drawing.registerChart(chart), ns.r + '/chart');
  ref.setAttributeNS(ns.r, 'r:id', id);
}

function makeTable(tree: Element, table: Table & SlideObject, id: number, ns: Namespaces) {
  const raw = parseXml(`<p:graphicFrame ${declarations(ns)}>
    <p:nvGraphicFramePr><p:cNvPr id="${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <a:graphic><a:graphicData uri="${ns.a.replace(/main$/, 'table')}"><a:tbl><a:tblPr/><a:tblGrid/></a:tbl></a:graphicData></a:graphic>
  </p:graphicFrame>`);
  const node = tree.ownerDocument.importNode(raw, true);
  child(child(node, 'nvGraphicFramePr'), 'cNvPr')!.setAttribute('name', table.name ?? t('表格'));
  setFrame(node, table.frame, ns);
  writeCells(node, table, ns);
  return node;
}

const borderTags = ['lnL', 'lnR', 'lnT', 'lnB'];
function writeBorders(props: Element, borders: TableBorder[], ns: Namespaces, fresh: boolean) {
  for (const [i, { stroke, edited }] of borders.entries()) {
    if (!fresh && !edited) continue;
    const tag = borderTags[i];
    const line = element(props, ns.a, 'a:' + tag, { w: Math.round((stroke?.width ?? 0) * 9525) });
    writePaint(line, stroke?.color, ns);
    const old = child(props, tag);
    if (old) old.replaceWith(line);
    else props.insertBefore(line, Array.from(props.children).find(n => !borderTags.slice(0, i).includes(n.localName)) ?? null);
  }
}

// Reuse source elements so untouched paragraphs, fields, hyperlinks and table extensions survive grid edits.
function writeCells(node: Element, table: Table, ns: Namespaces, original?: Table) {
  const root = child(child(child(node, 'graphic'), 'graphicData'), 'tbl');
  const gridNode = child(root, 'tblGrid');
  if (!root || !gridNode) throw new Error(t('找不到表格网格。'));
  const { grid } = table;
  const rows = children(root, 'tr');
  const source = rows.map(row => children(row, 'tc'));
  const sourceCell = (cell: TableCell) => cell.source && source[cell.source.row]?.[cell.source.column];
  const clone = (el: Element) => el.cloneNode(true) as Element;
  const renderText = (cell: TableCell, tc: Element, previous?: TextBody) => {
    const text = cell.text;
    if (!text || !cell.editableText || text === previous) return;
    const body = child(tc, 'txBody') ?? tc.insertBefore(element(tc, ns.a, 'a:txBody'), tc.firstChild);
    if (!child(body, 'bodyPr')) body.prepend(element(body, ns.a, 'a:bodyPr'));
    const props = child(tc, 'tcPr') ?? tc.appendChild(element(tc, ns.a, 'a:tcPr'));
    if (!cell.source) {
      const [t, r, b, l] = text.padding;
      for (const [key, value] of Object.entries({ marT: t, marR: r, marB: b, marL: l })) props.setAttribute(key, String(Math.round(value * 9525)));
      body.append(element(body, ns.a, 'a:lstStyle'));
      if (!cell.mergedFrom || !rows.length) writeNewText(body, text, ns);
    }
    // A newly inserted anchor can also inherit formatted paragraphs from imported cells.
    if (cell.mergedFrom && rows.length) {
      for (const p of children(body, 'p')) p.remove();
      for (const part of cell.mergedFrom) {
        const src = sourceCell(part);
        const copy = src ? clone(src) : element(tc, ns.a, 'a:tc');
        renderText(part, copy);
        for (const p of children(child(copy, 'txBody'), 'p')) body.insertBefore(p, child(body, 'extLst') ?? null);
      }
    }
    if (!child(body, 'p')) body.insertBefore(element(body, ns.a, 'a:p'), child(body, 'extLst') ?? null);
    writeCellLayout(props, text, ns, body, previous);
    if ((cell.source || (cell.mergedFrom && rows.length)) && cell.textEdits?.length) {
      const value = text.paragraphs.map(p => p.runs.map(r => r.text).join('')).join('\n');
      setText(body, value, ns, text, cell.textEdits);
    }
  };

  const rebuild = grid.structural || !rows.length;
  if (rebuild) {
    const originals = children(gridNode, 'gridCol');
    originals.forEach(n => n.remove());
    for (const band of grid.columns) {
      const col = band.source === undefined ? element(gridNode, ns.a, 'a:gridCol') : originals[band.source];
      col.setAttribute('w', String(Math.round(band.size * 9525)));
      gridNode.insertBefore(col, child(gridNode, 'extLst') ?? null);
    }
    rows.forEach(n => n.remove());
  }
  const owners = ownersOf(table);
  const prior = new Map(original?.cells.map(c => [c.source, c.text]));
  for (const [r, band] of grid.rows.entries()) {
    const base = band.source === undefined ? undefined : rows[band.source];
    const row = !rebuild ? rows[r] : base ? clone(base) : element(root, ns.a, 'a:tr');
    if (rebuild) {
      children(row, 'tc').forEach(tc => tc.remove());
      row.setAttribute('h', String(Math.round(band.size * 9525)));
      root.insertBefore(row, child(root, 'extLst') ?? null);
    }
    for (const [c, column] of grid.columns.entries()) {
      const cell = owners[r][c];
      if (!cell) {
        if (rebuild) throw new Error(t('表格含有不完整的单元格，无法写入结构更改。'));
        continue;
      }
      const anchor = cell.row === r && cell.column === c;
      const raw = band.source !== undefined && column.source !== undefined ? source[band.source]?.[column.source] : undefined;
      const src = anchor ? sourceCell(cell) : raw && (attr(raw, 'hMerge') || attr(raw, 'vMerge')) ? raw : undefined;
      const tc = rebuild ? src ? clone(src) : element(row, ns.a, 'a:tc') : src;
      if (!tc) continue;
      if (rebuild) {
        for (const key of ['rowSpan', 'gridSpan', 'hMerge', 'vMerge']) tc.removeAttribute(key);
        if (r === cell.row && cell.rowSpan > 1) tc.setAttribute('rowSpan', String(cell.rowSpan));
        if (c === cell.column && cell.colSpan > 1) tc.setAttribute('gridSpan', String(cell.colSpan));
        if (c !== cell.column) tc.setAttribute('hMerge', '1');
        if (r !== cell.row) tc.setAttribute('vMerge', '1');
        if (!anchor && !src) {
          const body = tc.appendChild(element(tc, ns.a, 'a:txBody'));
          body.append(element(body, ns.a, 'a:bodyPr'), element(body, ns.a, 'a:lstStyle'), element(body, ns.a, 'a:p'));
        }
        row.insertBefore(tc, child(row, 'extLst') ?? null);
      }
      if (anchor) renderText(cell, tc, prior.get(cell.source));
      if (!rebuild && !grid.borderChanged && !cell.fillChanged) continue;
      const props = child(tc, 'tcPr') ?? tc.appendChild(element(tc, ns.a, 'a:tcPr'));
      if ((cell.fillChanged || !src) && (!cell.fill || cell.fill.kind === 'solid')) writePaint(props, cell.fill?.color, ns);
      writeBorders(props, [grid.vertical[r][c], grid.vertical[r][c + 1], grid.horizontal[r][c], grid.horizontal[r + 1][c]], ns, !src);
    }
  }
  if (rebuild) resizeTableGrid(node, table.frame);
}

function writePictureMask(node: Element, picture: Picture, ns: Namespaces) {
  const props = child(node, 'spPr')!;
  const preset = element(props, ns.a, 'a:prstGeom', { prst: picture.geometry ?? 'rect' });
  preset.append(element(preset, ns.a, 'a:avLst'));
  const previous = child(props, 'prstGeom') ?? child(props, 'custGeom');
  if (previous) previous.replaceWith(preset);
  else {
    const transform = child(props, 'xfrm');
    if (transform) transform.after(preset);
    else props.prepend(preset);
  }
}

function writeCrop(fill: Element, crop: Insets, ns: Namespaces) {
  child(fill, 'srcRect')?.remove();
  const [l, t, r, b] = crop.map(value => Math.round(value * 100000));
  if (l || t || r || b) child(fill, 'blip')!.after(element(fill, ns.a, 'a:srcRect', { l, t, r, b }));
}

function updatePicture(node: Element, picture: Picture, ns: Namespaces, drawing: DrawingContext) {
  const fill = child(node, 'blipFill');
  const blip = child(fill, 'blip');
  if (!fill || !blip) throw new Error(t('无法找到原始图片。'));
  if (picture.embedded) {
    // An existing rId or media part can also be used by another picture. Only rebind this blip.
    const part = drawing.registerPicture(picture.embedded);
    const id = addRelationship(drawing.relations, drawing.part, part, ns.r + '/image');
    const source = element(fill, ns.a, 'a:blip');
    source.setAttributeNS(ns.r, 'r:embed', id);
    blip.replaceWith(source);
    child(fill, 'tile')?.remove();
    child(fill, 'stretch')?.remove();
    const stretch = element(fill, ns.a, 'a:stretch');
    stretch.append(element(fill, ns.a, 'a:fillRect'));
    fill.append(stretch);
  }
  writeCrop(fill, picture.fill.crop, ns);
}

function makePicture(tree: Element, picture: Picture & SlideObject, id: number, ns: Namespaces, drawing: DrawingContext) {
  if (!picture.embedded) throw new Error(t('找不到新增图片的数据。'));
  const part = drawing.registerPicture(picture.embedded);
  const relationship = addRelationship(drawing.relations, drawing.part, part, ns.r + '/image');
  const node = tree.ownerDocument.importNode(parseXml(`<p:pic ${declarations(ns)}>
    <p:nvPicPr><p:cNvPr id="${id}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
    <p:blipFill><a:blip r:embed="${relationship}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
    <p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`), true);
  child(child(node, 'nvPicPr'), 'cNvPr')!.setAttribute('name', picture.name ?? t("图片 {0}", id));
  if (picture.geometry) writePictureMask(node, picture, ns);
  if (picture.placeholder) writePlaceholder(node, picture, ns);
  writeCrop(child(node, 'blipFill')!, picture.fill.crop, ns);
  setFrame(node, picture.frame, ns);
  return node;
}

function makeGroup(tree: Element, group: SlideObject & Group, id: number, ns: Namespaces) {
  const node = element(tree, ns.p, 'p:grpSp');
  const nv = node.appendChild(element(node, ns.p, 'p:nvGrpSpPr'));
  nv.append(element(nv, ns.p, 'p:cNvPr', { id, name: group.name ?? t("组合 {0}", id) }),
    element(nv, ns.p, 'p:cNvGrpSpPr'), element(nv, ns.p, 'p:nvPr'));
  const props = node.appendChild(element(node, ns.p, 'p:grpSpPr'));
  setFrame(node, group.frame, ns);
  const transform = child(props, 'xfrm')!;
  const { x, y, width, height } = group.childFrame;
  transform.append(element(transform, ns.a, 'a:chOff', { x: Math.round(x * 9525), y: Math.round(y * 9525) }),
    element(transform, ns.a, 'a:chExt', { cx: Math.round(width * 9525), cy: Math.round(height * 9525) }));
  return node;
}

function pruneDrawingReferences(root: Element, ids: Set<string>) {
  if (!ids.size) return;
  for (const connector of ['stCxn', 'endCxn']) {
    for (const link of Array.from(root.getElementsByTagNameNS('*', connector))) {
      if (ids.has(attr(link, 'id') ?? '')) link.remove();
    }
  }
  for (const build of Array.from(child(child(root, 'timing'), 'bldLst')?.children ?? [])) {
    if (ids.has(attr(build, 'spid') ?? '')) build.remove();
  }
  for (const target of Array.from(root.getElementsByTagNameNS('*', 'spTgt'))) {
    if (!ids.has(attr(target, 'spid') ?? '')) continue;
    let owner: Element | null = target.parentElement;
    while (owner && !['cBhvr', 'cMediaNode', 'cond', 'timing'].includes(owner.localName)) owner = owner.parentElement;
    if (owner?.localName === 'cond') owner.remove();
    else if (owner && owner.localName !== 'timing') owner.parentElement?.remove();
  }
}

interface ObjectCopySource { tree: Element; relations?: Element; originals: Map<string, SlideObject> }
interface DrawingContext {
  sources: ReadonlyMap<string, ObjectCopySource>; part: string; relations: Element;
  discardedCharts: Set<string>;
  registerChart: (chart: Chart) => string;
  registerPicture: (picture: EmbeddedPicture) => string;
}

async function readObjectCopySources(zip: JSZip, document: EditablePresentation, source: PptxSource) {
  const parts = new Set<string>();
  const visit = (objects: SlideObject[]) => {
    for (const object of objects) {
      if (object.origin?.copyPart) parts.add(object.origin.copyPart);
      if (object.kind === 'group' && !object.diagramPart) visit(object.children);
    }
  };
  for (const slide of document.slides) visit(slide.objects);
  const templates = new Map<string, ObjectCopySource>();
  for (const part of parts) {
    const sourceSlide = source.slides.find((slide) => slide.part === part);
    const tree = child(child(await readXml(zip, part), 'cSld'), 'spTree');
    if (!sourceSlide || !tree) throw new Error(t('无法读取复制对象的原始幻灯片。'));
    const originals = new Map<string, SlideObject>();
    const index = (objects: SlideObject[]) => {
      for (const object of objects) {
        if (object.origin) originals.set(object.origin.path, object);
        if (object.kind === 'group' && !object.diagramPart) index(object.children);
      }
    };
    index(sourceSlide.original.objects);
    templates.set(part, { tree, originals, relations: await readXml(zip, relationshipPath(part)) });
  }
  return templates;
}

function cloneDrawingObject(copyPart: string, path: string, root: Element, context: DrawingContext, used: Set<number>, ns: Namespaces) {
  const source = context.sources.get(copyPart);
  const original = source?.originals.get(path);
  let template = source?.tree;
  for (const segment of path.split('/')) template = template?.children[Number(segment)];
  if (!source || !original || !template) throw new Error(t('无法读取要粘贴的对象。'));
  const node = root.ownerDocument.importNode(template, true);
  const ids = new Map<string, number>();
  for (const props of Array.from(node.getElementsByTagNameNS(ns.p, 'cNvPr'))) {
    const id = nextId(used, 1, 0xffffffff);
    ids.set(attr(props, 'id') ?? '', id);
    props.setAttribute('id', String(id));
  }
  for (const connector of ['stCxn', 'endCxn']) {
    for (const link of Array.from(node.getElementsByTagNameNS(ns.a, connector))) {
      const id = ids.get(attr(link, 'id') ?? '');
      if (id === undefined) link.remove();
      else link.setAttribute('id', String(id));
    }
  }
  const relations = new Map(children(source.relations, 'Relationship').map((relation) => [attr(relation, 'Id'), relation]));
  const copiedIds = new Map<string, string>();
  for (const element of [node, ...Array.from(node.getElementsByTagName('*'))]) {
    for (const reference of Array.from(element.attributes)) {
      if (!reference.namespaceURI?.endsWith('/relationships')) continue;
      const originalId = reference.value;
      const relation = relations.get(originalId);
      if (!relation) {
        element.removeAttributeNode(reference);
        continue;
      }
      let id = copiedIds.get(originalId);
      if (!id) {
        const type = attr(relation, 'Type') ?? '';
        const value = attr(relation, 'Target') ?? '';
        const mode = attr(relation, 'TargetMode');
        const part = mode?.toLowerCase() !== 'external' && resolvePart(copyPart, value);
        const target = part ? relativeTarget(context.part, part) + (value.match(/[?#].*$/)?.[0] ?? '') : value;
        const existing = children(context.relations, 'Relationship').find((item) =>
          attr(item, 'Type') === type && attr(item, 'TargetMode') === mode && attr(item, 'Target') === target);
        id = attr(existing, 'Id') ?? appendRelationship(context.relations, target, type, mode);
        copiedIds.set(originalId, id);
      }
      reference.value = id;
    }
  }
  return { object: original, node };
}

// A copied group has already had its relationships and connector IDs remapped. Patch its
// existing text nodes in place so copying and replacing text commute without re-cloning shapes.
function writeCopiedGroupText(parent: Element, group: Group, ns: Namespaces) {
  for (const object of group.children) {
    if (!object.origin || object.origin.readOnly) continue;
    const node = parent.children[Number(object.origin.path.split('/').at(-1))];
    if (object.kind === 'group' && !object.diagramPart && node?.localName === 'grpSp') {
      writeCopiedGroupText(node, object, ns);
    } else if (object.kind === 'table' && node) {
      writeCells(node, object, ns);
    } else if (object.kind === 'shape' && object.textEdits?.length) {
      const body = child(node, 'txBody');
      if (!body) throw new Error(t('无法保存组合内的文字。'));
      setText(body, objectText(object), ns, object.text, object.textEdits);
    }
  }
}

function applySlide(root: Element, slide: EditableSlide, ns: Namespaces, drawing: DrawingContext) {
  const tree = child(child(root, 'cSld'), 'spTree');
  if (!tree) throw new Error(t('无法找到幻灯片的对象列表。'));
  const previous = slide.source?.original.objects ?? [];
  const originals = new Map<string, { object: SlideObject; node: Element }>();
  const known = new Set<Element>();
  const snapshots = new Map<Element, Element[]>();
  const diagrams: Group[] = [];
  const capture = (parent: Element, objects: SlideObject[]) => {
    const nodes = Array.from(parent.children);
    snapshots.set(parent, nodes);
    for (const object of objects) {
      if (!object.origin || originals.has(object.origin.path)) continue;
      const node = nodes[Number(object.origin.path.split('/').at(-1))];
      if (!node) throw new Error(t('无法找到导出所需的原始对象。'));
      originals.set(object.origin.path, { object, node });
      known.add(node);
      if (object.kind === 'group' && node.localName === 'grpSp' && !object.origin.readOnly) capture(node, object.children);
    }
  };
  capture(tree, previous);
  const nodeIds = () => Array.from(tree.getElementsByTagNameNS(ns.p, 'cNvPr'), (node) => attr(node, 'id') ?? '').filter(Boolean);
  const originalIds = nodeIds();
  const used = new Set(originalIds.map(Number));
  const decorations = new Set(previous.filter((object) => !object.origin));
  const written = new Map<SlideObject, Element>();
  const drawingNode = (node: Element) => !(node.namespaceURI === ns.p && ['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(node.localName));
  const orderChildren = (parent: Element, items: SlideObject[]) => {
    const desired = Array.from(new Set(items.filter(object => !decorations.has(object)).map(object => {
      const node = writeObject(object);
      const info = child(node.firstElementChild ?? undefined, 'cNvPr');
      if (info && !object.origin?.readOnly) {
        if (object.hidden) info.setAttribute('hidden', '1');
        else if (object.hidden === false) info.removeAttribute('hidden');
        if (object.layerName) info.setAttribute('name', object.layerName);
        if (object.locked !== undefined || object.layerName) {
          const uri = 'urn:owloffice:slide:layer';
          const list = child(info, 'extLst');
          const old = children(list, 'ext').find(ext => attr(ext, 'uri') === uri);
          old?.remove();
          if (object.locked || object.layerName) {
            const extensions = list ?? info.appendChild(element(info, ns.a, 'a:extLst'));
            const ext = extensions.appendChild(element(info, ns.a, 'a:ext', { uri }));
            ext.append(element(info, uri, 'owl:layer', { locked: Number(!!object.locked), renamed: Number(!!object.layerName) }));
          } else if (list && !list.children.length) list.remove();
        }
      }
      written.set(object, node);
      return node;
    })));
    // Keep unparsed drawing nodes in their original relative slots while changing the known siblings.
    const slots = Array.from({ length: desired.length + 1 }, (): Element[] => []);
    let slot = 0;
    for (const node of snapshots.get(parent) ?? []) {
      if (!drawingNode(node)) continue;
      if (known.has(node)) slot++;
      else slots[Math.min(slot, desired.length)].push(node);
    }
    const ordered = desired.flatMap((node, index) => [...slots[index], node]).concat(slots[desired.length]);
    const actual = Array.from(parent.children).filter(drawingNode);
    if (ordered.length === actual.length && ordered.every((node, index) => node === actual[index])) return;
    const retained = new Set(ordered);
    for (const node of actual) if (!retained.has(node)) node.remove();
    const end = child(parent, 'extLst') ?? null;
    for (const node of ordered) parent.insertBefore(node, end);
  };
  function writeObject(updated: SlideObject): Element {
    if (!updated.origin) {
      const id = nextId(used, 1, 0xffffffff);
      if (isConnector(updated)) return makeConnector(tree!, updated, id, ns);
      if (updated.kind === 'shape') return makeShape(tree!, updated, id, ns, slide.design?.kind === 'layout');
      if (updated.kind === 'chart') return makeChart(tree!, updated, id, ns, drawing);
      if (updated.kind === 'table') return makeTable(tree!, updated, id, ns);
      if (updated.kind === 'picture') return makePicture(tree!, updated, id, ns, drawing);
      if (updated.kind === 'group') {
        const group = makeGroup(tree!, updated, id, ns);
        orderChildren(group, updated.children);
        return group;
      }
      throw new Error(t('发现无法导出的新增对象。'));
    }
    const { copyPart, path } = updated.origin;
    const entry = copyPart ? cloneDrawingObject(copyPart, path, root, drawing, used, ns) : originals.get(path);
    if (!entry) throw new Error(t('无法找到导出所需的原始对象。'));
    const { object: original, node } = entry;
    if (updated === original || updated.origin.readOnly) return node;
    const slotChanged = original.placeholder?.role !== updated.placeholder?.role || original.placeholder?.index !== updated.placeholder?.index;
    if (slotChanged) writePlaceholder(node, updated, ns);
    const sizeChanged = original.frame.width !== updated.frame.width || original.frame.height !== updated.frame.height;
    const rotationChanged = original.frame.rotation !== updated.frame.rotation;
    const flipChanged = original.frame.flipX !== updated.frame.flipX || original.frame.flipY !== updated.frame.flipY;
    if (slotChanged || updated.origin.copyPart || sizeChanged || rotationChanged || flipChanged || original.frame.x !== updated.frame.x || original.frame.y !== updated.frame.y) {
      setFrame(node, updated.frame, ns, { resize: sizeChanged, rotate: rotationChanged, flip: flipChanged });
      if (sizeChanged && updated.kind === 'table') resizeTableGrid(node, updated.frame);
      if (sizeChanged && updated.kind === 'group') {
        if (node.localName === 'grpSp') preserveChildExtent(child(child(node, 'grpSpPr'), 'xfrm')!, updated, ns.a);
        else if (updated.diagramPart && !updated.diagramFallback) diagrams.push(updated);
      }
    }
    if (updated.kind === 'chart' && updated.edited) attachChart(node, updated, ns, drawing);
    if (original.kind === 'table' && updated.kind === 'table' && original.cells !== updated.cells) {
      writeCells(node, updated, ns, original);
    }
    if (original.kind === 'picture' && updated.kind === 'picture') {
      if (original.fill !== updated.fill) updatePicture(node, updated, ns, drawing);
      if (original.geometry !== updated.geometry) writePictureMask(node, updated, ns);
    }
    if (original.kind === 'shape' && updated.kind === 'shape') {
      let body = child(node, 'txBody');
      const layoutSlot = slide.design?.kind === 'layout' && updated.placeholder;
      // Resetting a newly typed prompt before applying must leave native sample text intact.
      const editPrompt = layoutSlot && (original.prompt || objectText(updated).trim());
      if (editPrompt && updated.text && original.text !== updated.text) {
        markLayoutPrompt(node, updated);
        if (!body) {
          body = node.insertBefore(element(node, ns.p, 'p:txBody'), child(node, 'extLst') ?? null);
          body.append(element(body, ns.a, 'a:bodyPr'), element(body, ns.a, 'a:lstStyle'), element(body, ns.a, 'a:p'));
        } else if (!original.prompt) {
          // PowerPoint's sample paragraphs were not in the editor. Start the edit log at empty text.
          setText(body, '', ns, undefined);
        }
      }
      if (body && updated.text && original.text !== updated.text) {
        writeBodyLayout(body, updated.text, ns, original.text);
        if (original.text?.paragraphs !== updated.text.paragraphs && (!layoutSlot || editPrompt)) {
          const fields = updated.text.paragraphs.flatMap(p => p.runs.filter(r => r.field));
          if (fields.length) {
            // A reorder changes cached values only. Keep the original field IDs, types and surrounding runs.
            Array.from(body.getElementsByTagNameNS(ns.a, 'fld')).forEach((node, index) => {
              if (fields[index] && fields[index].field === attr(node, 'type')?.toLowerCase()) {
                const text = child(node, 't') ?? node.appendChild(element(node, ns.a, 'a:t'));
                text.textContent = fields[index].text;
              }
            });
          } else setText(body, objectText(updated), ns, updated.text, updated.textEdits);
        }
      }
      const fill = original.fill !== updated.fill;
      const outline = original.stroke !== updated.stroke;
      if (fill || outline) writeShapePaint(node, updated, ns, fill, outline);
    }
    if (node.localName === 'grpSp' && original.kind === 'group' && updated.kind === 'group' && original.children !== updated.children) {
      if (updated.origin.copyPart) writeCopiedGroupText(node, updated, ns);
      else orderChildren(node, updated.children);
    }
    return node;
  }
  orderChildren(tree, slide.objects);
  // Resolve links after writing all siblings, including targets above the connector in z-order.
  const targetIds = new Map<string, string>();
  for (const [object, node] of written) {
    const id = attr(child(node.firstElementChild ?? undefined, 'cNvPr'), 'id');
    if (id && object.linkKey) targetIds.set(object.linkKey, id);
  }
  for (const [object, node] of written) {
    if (!isConnector(object)) continue;
    const original = object.origin && originals.get(object.origin.path)?.object;
    if (!object.origin?.copyPart && isConnector(original) && object.connector === original.connector) continue;
    const props = child(child(node, 'nvCxnSpPr'), 'cNvCxnSpPr');
    if (!props) continue;
    for (const [name, attachment] of [['stCxn', object.connector.start], ['endCxn', object.connector.end]] as const) {
      child(props, name)?.remove();
      const id = attachment && targetIds.get(attachment.target);
      if (id && attachment) props.insertBefore(element(props, ns.a, 'a:' + name, { id, idx: attachment.site }), child(props, 'extLst') ?? null);
    }
  }
  // A replacement gets its own chart relationship. Retain references still used by a sibling.
  const chartRefs = new Set(Array.from(root.getElementsByTagNameNS('*', '*'), node => relationshipId(node)));
  for (const rel of children(drawing.relations, 'Relationship')) {
    if (attr(rel, 'Type') !== ns.r + '/chart' || chartRefs.has(attr(rel, 'Id'))) continue;
    const target = resolvePart(drawing.part, attr(rel, 'Target') ?? '');
    if (target && !attr(rel, 'TargetMode')) drawing.discardedCharts.add(target);
    rel.remove();
  }
  const remaining = new Set(nodeIds());
  pruneDrawingReferences(root, new Set(originalIds.filter((id) => !remaining.has(id))));
  return diagrams;
}

// A copied slide or another master may still use a detached image, chart or workbook.
async function removeUnusedParts(zip: JSZip, types: Element, directory: string, detached: Set<string>, images: Set<string>) {
  if (!detached.size && !images.size) return false;
  const charts = new Set(children(types, 'Override').flatMap(node => {
    const path = attr(node, 'PartName')?.slice(1);
    return path && detached.has(path) && attr(node, 'ContentType')?.endsWith('.drawingml.chart+xml') ? [path] : [];
  }));
  if (!charts.size && !images.size) return false;
  const books = new Map<string, Set<string>>();
  for (const rels of zip.file(/\.rels$/)) {
    const from = rels.name.replace(/(^|\/)_rels\//, '$1').slice(0, -5);
    const root = await readXml(zip, rels.name);
    if (!root) return false;
    for (const rel of children(root, 'Relationship')) {
      if (attr(rel, 'TargetMode')?.toLowerCase() === 'external') continue;
      const target = resolvePart(from, attr(rel, 'Target') ?? '');
      if (!target) continue;
      charts.delete(target);
      images.delete(target);
      if (!target.startsWith(directory + 'embeddings/') || !/\.xlsx$/i.test(target)) continue;
      const users = books.get(target) ?? new Set<string>();
      users.add(from);
      books.set(target, users);
    }
  }
  const unused = new Set([...charts, ...images]);
  for (const [path, users] of books) if ([...users].every(part => charts.has(part))) unused.add(path);
  for (const path of unused) {
    zip.remove(path);
    zip.remove(relationshipPath(path));
  }
  for (const type of children(types, 'Override')) {
    if (unused.has(attr(type, 'PartName')?.slice(1) ?? '')) type.remove();
  }
  return unused.size > 0;
}

async function removeSlide(zip: JSZip, part: string, types: Element) {
  const relsPart = relationshipPath(part);
  const relations = await readXml(zip, relsPart);
  const notes = children(relations, 'Relationship').find((rel) => attr(rel, 'Type')?.endsWith('/notesSlide') && attr(rel, 'TargetMode') !== 'External');
  const target = attr(notes, 'Target');
  const notesPart = target && resolvePart(part, target);
  const comments = children(relations, 'Relationship').filter(rel =>
    attr(rel, 'Type')?.endsWith('/comments') && attr(rel, 'TargetMode') !== 'External')
    .map(rel => resolvePart(part, attr(rel, 'Target') ?? ''));
  for (const path of [part, notesPart, ...comments]) {
    if (!path) continue;
    zip.remove(path);
    zip.remove(relationshipPath(path));
    children(types, 'Override').find((item) => attr(item, 'PartName') === '/' + path)?.remove();
  }
}

async function removeSlideLinks(zip: JSZip, part: string, deleted: Set<string>) {
  const relsPart = relationshipPath(part);
  const relations = await readXml(zip, relsPart);
  const ids = new Set<string>();
  for (const relation of children(relations, 'Relationship')) {
    const id = attr(relation, 'Id');
    const target = attr(relation, 'Target');
    if (!id || !target || attr(relation, 'TargetMode')?.toLowerCase() === 'external'
      || !attr(relation, 'Type')?.endsWith('/slide') || !deleted.has(resolvePart(part, target) ?? '')) continue;
    ids.add(id);
    relation.remove();
  }
  if (!relations || !ids.size) return;
  const root = await readXml(zip, part);
  if (!root) return;
  for (const link of ['hlinkClick', 'hlinkHover', 'hlinkMouseOver']) {
    for (const node of Array.from(root.getElementsByTagNameNS('*', link))) {
      if (ids.has(relationshipId(node) ?? '')) node.remove();
    }
  }
  saveXml(zip, part, root);
  saveXml(zip, relsPart, relations);
}

async function copySlideParts(zip: JSZip, types: Element, sourcePart: string, slidePart: string) {
  const copies = new Map<string, string>();
  // Clone slide-local parts with backlinks or editable geometry. Layouts and media stay shared.
  const localTypes = new Set(['notesSlide', 'comments', 'comment', 'tags', 'diagramData', 'diagramDrawing']);
  async function copy(from: string, to: string) {
    const file = zip.file(from);
    if (!file) throw new Error(t('找不到要复制的幻灯片内容。'));
    copies.set(from, to);
    zip.file(to, await file.async('uint8array'));
    const originalType = children(types, 'Override').find((node) => attr(node, 'PartName') === '/' + from);
    if (originalType) {
      const type = originalType.cloneNode() as Element;
      type.setAttribute('PartName', '/' + to);
      types.append(type);
    } else if (to === slidePart) override(types, to, to.includes('/slideMasters/') ? 'slideMaster' : to.includes('/slideLayouts/') ? 'slideLayout' : 'slide');
    const relations = await readXml(zip, relationshipPath(from));
    if (!relations) return;
    for (const relation of children(relations, 'Relationship')) {
      if (attr(relation, 'TargetMode')?.toLowerCase() === 'external') continue;
      const target = attr(relation, 'Target') ?? '';
      const part = target && resolvePart(from, target);
      if (!part) continue;
      const type = attr(relation, 'Type')?.split('/').at(-1) ?? '';
      if (!copies.has(part) && localTypes.has(type) && zip.file(part)) {
        const stem = part.replace(/\d*\.xml$/i, '');
        await copy(part, nextPart(zip, stem));
      }
      const copied = copies.get(part);
      if (copied || from.slice(0, from.lastIndexOf('/')) !== to.slice(0, to.lastIndexOf('/'))) {
        relation.setAttribute('Target', relativeTarget(to, copied ?? part) + (target.match(/[?#].*$/)?.[0] ?? ''));
      }
    }
    saveXml(zip, relationshipPath(to), relations);
  }
  await copy(sourcePart, slidePart);
  return copies;
}

function slideChanged(slide: EditableSlide) {
  const original = slide.source?.original;
  return reviewChanged(slide) || slide.objects !== original?.objects || Boolean(slide.hidden) !== Boolean(original?.hidden) ||
    slide.backgroundOverride !== undefined || slide.layoutPart !== original?.layoutPart ||
    Boolean(slide.hideMaster) !== Boolean(original?.hideMaster);
}

function backgroundColor(parent: Element, css: string, ns: Namespaces) {
  const hex = cssToHex(css);
  if (!hex) throw new Error(t('无法保存渐变色。'));
  const rgb = parent.appendChild(element(parent, ns.a, 'a:srgbClr', { val: hex.slice(1) }));
  const alpha = /^rgba\([^,]+,[^,]+,[^,]+,\s*([\d.]+)/.exec(css);
  if (alpha) rgb.append(element(rgb, ns.a, 'a:alpha', { val: Math.round(Number(alpha[1]) * 100000) }));
}

function writeBackground(root: Element, color: SlideBackground, ns: Namespaces, imageId?: string) {
  const content = child(root, 'cSld')!;
  child(content, 'bg')?.remove();
  if (!color) return;
  const bg = element(content, ns.p, 'p:bg');
  const props = bg.appendChild(element(bg, ns.p, 'p:bgPr'));
  if ('kind' in color && color.kind === 'image') {
    if (!imageId) throw new Error(t('找不到新增图片的数据。'));
    const fill = props.appendChild(element(props, ns.a, 'a:blipFill'));
    const blip = fill.appendChild(element(fill, ns.a, 'a:blip'));
    blip.setAttributeNS(ns.r, 'r:embed', imageId);
    const amt = Math.round((color.opacity ?? 1) * 100000);
    if (amt !== 100000) blip.append(element(blip, ns.a, 'a:alphaModFix', { amt }));
    writeCrop(fill, color.crop, ns);
    if (color.tile) {
      const tile = color.tile;
      fill.append(element(fill, ns.a, 'a:tile', { tx: Math.round(tile.x * 9525), ty: Math.round(tile.y * 9525),
        sx: Math.round(tile.scaleX * 100000), sy: Math.round(tile.scaleY * 100000), algn: tile.alignment, flip: tile.flip }));
    } else {
      const stretch = fill.appendChild(element(fill, ns.a, 'a:stretch'));
      const [l, tInset, r, b] = color.inset.map(value => Math.round(value * 100000));
      stretch.append(element(stretch, ns.a, 'a:fillRect', { l, t: tInset, r, b }));
    }
  } else if ('kind' in color && color.kind === 'pattern') {
    const fill = props.appendChild(element(props, ns.a, 'a:pattFill', { prst: color.preset }));
    for (const [tag, css] of [['a:fgClr', color.foreground], ['a:bgClr', color.background]]) {
      const node = fill.appendChild(element(fill, ns.a, tag));
      backgroundColor(node, css, ns);
    }
  } else if ('kind' in color) {
    const fill = props.appendChild(element(props, ns.a, 'a:gradFill'));
    const list = fill.appendChild(element(fill, ns.a, 'a:gsLst'));
    for (const stop of color.stops) {
      const node = list.appendChild(element(list, ns.a, 'a:gs', { pos: Math.round(stop.offset * 100000) }));
      backgroundColor(node, stop.color, ns);
    }
    const angle = Math.round(color.angle * 10800000 / Math.PI);
    fill.append(element(fill, ns.a, 'a:lin', { ang: (angle % 21600000 + 21600000) % 21600000, scaled: Number(color.scaled) }));
  } else {
    const fill = props.appendChild(element(props, ns.a, 'a:solidFill'));
    if (color.colorScheme) fill.append(element(fill, ns.a, 'a:schemeClr', { val: color.colorScheme.slot }));
    else backgroundColor(fill, color.color, ns);
  }
  props.append(element(props, ns.a, 'a:effectLst'));
  content.prepend(bg);
}

// Section membership uses numeric presentation slide IDs, independent of relationship IDs and filenames.
function writeSections(main: Element, slides: EditableSlide[], ids: Element[], ns: Namespaces) {
  const p14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
  const previous = main.getElementsByTagNameNS(p14, 'sectionLst')[0];
  if (!slides.some(slide => slide.section)) {
    previous?.parentElement?.remove();
    return;
  }
  const extensions = child(main, 'extLst') ?? main.appendChild(element(main, ns.p, 'p:extLst'));
  const ext = previous?.parentElement ?? extensions.appendChild(element(main, ns.p, 'p:ext', {
    uri: '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}',
  }));
  const list = previous ?? ext.appendChild(element(ext, p14, 'p14:sectionLst'));
  const existing = new Map(children(list, 'section').map(node => [attr(node, 'id'), node]));
  const sections: Element[] = [];
  const seen = new Set<string>();
  let last: string | undefined, members: Element | undefined;
  for (const [index, slide] of slides.entries()) {
    const section = slide.section;
    if (!section) { last = undefined; continue; }
    if (section.id !== last) {
      last = section.id;
      const id = seen.has(last) ? newSection(section.name).id : last;
      seen.add(id);
      const node = existing.get(id) ?? element(list, p14, 'p14:section', { id });
      node.setAttribute('name', section.name);
      members = element(node, p14, 'p14:sldIdLst');
      child(node, 'sldIdLst')?.remove();
      node.prepend(members);
      sections.push(node);
    }
    members!.append(element(list, p14, 'p14:sldId', { id: attr(ids[index], 'id')! }));
  }
  list.replaceChildren(...sections);
}

type DesignEdit = { theme: ThemePreset } | { master: MasterDraft };

export async function writePptx(document: EditablePresentation, source: PptxSource, edit?: DesignEdit): Promise<Blob> {
  const slidesChanged = document.slides.length !== source.slides.length || document.slides.some((slide, index) =>
    slide.duplicate || slide.source !== source.slides[index]);
  const sectionsChanged = document.slides.some(slide => slide.section !== slide.source?.original.section);
  if (!edit && !slidesChanged && !sectionsChanged && !document.slides.some(slideChanged)) {
    return new Blob([source.data], { type: pptxType });
  }
  const zip = await JSZip.loadAsync(source.data);
  const main = await readXml(zip, source.mainPart);
  const list = child(main, 'sldIdLst');
  const types = await readXml(zip, '[Content_Types].xml');
  const mainRelsPart = relationshipPath(source.mainPart);
  const mainRels = await readXml(zip, mainRelsPart);
  if (!main || !list || !types || !mainRels) throw new Error(t('此演示文稿的文件结构不支持保存。'));
  const ns = namespaceSet(main);
  const hasReview = document.slides.some(reviewChanged);
  const writeReview = reviewWriter(zip, source, main, mainRels, types);
  const objectCopySources = await readObjectCopySources(zip, document, source);
  const existing = new Map(children(list, 'sldId').map((node) => [relationshipId(node), node]));
  const numbers = new Set(children(list, 'sldId').map((node) => number(node, 'id')));
  const originals = document.slides.flatMap((slide) => slide.source && !slide.duplicate ? [slide.source] : []);
  const retained = new Set(originals.map((slide) => slide.relationship));
  const retainedParts = new Set(originals.map((slide) => slide.part));
  const deletedParts = new Set<string>();
  const relationshipById = new Map(children(mainRels, 'Relationship').map((node) => [attr(node, 'Id'), node]));
  const directory = source.mainPart.slice(0, source.mainPart.lastIndexOf('/') + 1);
  const media = new Map<EmbeddedPicture, string>();
  const registerPicture = (picture: EmbeddedPicture) => {
    const previous = media.get(picture);
    if (previous) return previous;
    const stem = directory + 'media/hump-image-';
    let index = media.size + 1;
    while (zip.file(`${stem}${index}.${picture.extension}`)) index++;
    const part = `${stem}${index}.${picture.extension}`;
    zip.file(part, picture.data);
    types.append(element(types, types.namespaceURI!, 'Override', { PartName: '/' + part, ContentType: `image/${picture.extension}` }));
    media.set(picture, part);
    return part;
  };
  // Each slide, layout and master owns its relationship IDs, even when the media is shared.
  const detachedImages = new Set<string>();
  async function updateBackground(root: Element, part: string, value?: SlideBackground, newRels?: Element) {
    if (value === undefined) return;
    const old = child(child(child(child(child(root, 'cSld'), 'bg'), 'bgPr'), 'blipFill'), 'blip');
    const oldId = old && relationshipId(old, 'embed');
    const picture = value && 'kind' in value && value.kind === 'image' ? value : undefined;
    if (!oldId && !picture) return writeBackground(root, value, ns);
    const path = relationshipPath(part);
    const rels = newRels ?? await readXml(zip, path) ?? createRelationships();
    const images = children(rels, 'Relationship').filter(rel =>
      attr(rel, 'Type') === ns.r + '/image' && attr(rel, 'TargetMode') !== 'External');
    const target = (rel: Element) => resolvePart(part, attr(rel, 'Target') ?? '');
    let id: string | undefined;
    if (picture) {
      const mediaPart = picture.embedded ? registerPicture(picture.embedded) : picture.mediaPart;
      if (!mediaPart || !zip.file(mediaPart)) throw new Error(t('找不到新增图片的数据。'));
      id = attr(images.find(rel => target(rel) === mediaPart), 'Id')
        ?? addRelationship(rels, part, mediaPart, ns.r + '/image');
    }
    writeBackground(root, value, ns, id);
    if (oldId && oldId !== id && !Array.from(root.getElementsByTagNameNS('*', '*')).some(node =>
      relationshipId(node, 'embed') === oldId || relationshipId(node) === oldId || relationshipId(node, 'link') === oldId)) {
      const previous = images.find(rel => attr(rel, 'Id') === oldId);
      const priorPart = previous && target(previous);
      if (priorPart && priorPart.startsWith(directory + 'media/')) detachedImages.add(priorPart);
      previous?.remove();
    }
    if (!newRels) saveXml(zip, path, rels);
  }

  // Never overwrite a chart shared by another slide or a pasted copy.
  const discardedCharts = new Set<string>();
  let chartNumber = 0;
  const registerChart = (chart: Chart) => {
    let part: string, book: string;
    do {
      chartNumber++;
      part = directory + 'charts/owl-chart-' + chartNumber + '.xml';
      book = directory + 'embeddings/owl-data-' + chartNumber + '.xlsx';
    } while (zip.file(part) || zip.file(book));
    const rels = createRelationships();
    addRelationship(rels, part, book, ns.r + '/package');
    saveXml(zip, relationshipPath(part), rels);
    const xml = chartXml(chart, ns);
    const original = chart.sourceData && zip.file(chart.sourceData.workbook);
    if (chart.sourceData && original) {
      // Style-only edits preserve the original workbook, ranges, formulas and caches.
      const root = parseXml(xml);
      const target = Array.from(root.getElementsByTagNameNS('*', 'ser'));
      for (const [index, source] of chart.sourceData.series.entries()) {
        for (const key of ['tx', 'cat', 'val']) {
          const saved = child(source, key);
          const slot = child(target[index], key);
          if (slot && saved) slot.replaceWith(root.ownerDocument.importNode(saved, true));
        }
      }
      saveXml(zip, part, root);
      zip.file(book, original.async('uint8array'));
    } else {
      zip.file(part, xml);
      zip.file(book, chartWorkbook(chart));
    }
    for (const [path, kind] of [[part, 'drawingml.chart+xml'], [book, 'spreadsheetml.sheet']]) {
      types.append(element(types, types.namespaceURI!, 'Override', { PartName: '/' + path,
        ContentType: 'application/vnd.openxmlformats-officedocument.' + kind }));
    }
    return part;
  };
  let layout = source.blankLayout;
  const diagramParts = new Set<string>();
  const sharedDiagrams = new Set<string>();
  const collectDiagrams = (objects: SlideObject[]) => {
    for (const object of objects) {
      if (object.kind !== 'group') continue;
      if (object.diagramPart) {
        if (diagramParts.has(object.diagramPart)) sharedDiagrams.add(object.diagramPart);
        diagramParts.add(object.diagramPart);
      }
      collectDiagrams(object.children);
    }
  };
  for (const slide of document.slides) if (!slide.duplicate) collectDiagrams(slide.objects);

  // Read the source parts before editing or deleting any originals. The copy's object model
  // contains the exact edits that were present at the moment the user duplicated the slide.
  const slideCopies = new Map<EditableSlide, { part: string; related: Map<string, string> }>();
  for (const slide of document.slides) {
    if (!slide.duplicate || !slide.source) continue;
    const part = nextPart(zip, directory + 'slides/slide');
    slideCopies.set(slide, { part, related: await copySlideParts(zip, types, slide.source.part, part) });
  }

  for (const original of source.slides) {
    if (retained.has(original.relationship)) continue;
    relationshipById.get(original.relationship)?.remove();
    if (!retainedParts.has(original.part)) deletedParts.add(original.part);
    for (const custom of Array.from(child(main, 'custShowLst')?.getElementsByTagNameNS(ns.p, 'sld') ?? [])) {
      if (relationshipId(custom) === original.relationship) custom.remove();
    }
  }

  const pageParts: string[] = [];
  const ids: Element[] = [];
  const addSlideId = (part: string) => {
    retainedParts.add(part);
    const relationship = addRelationship(mainRels, source.mainPart, part, ns.r + '/slide');
    const id = element(list, ns.p, 'p:sldId', { id: nextId(numbers, 256, 0x80000000) });
    id.setAttributeNS(ns.r, 'r:id', relationship);
    ids.push(id);
  };
  for (const slide of document.slides) {
    const copy = slideCopies.get(slide);
    if (slide.source) {
      const { relationship, original } = slide.source;
      const part = copy?.part ?? slide.source.part;
      pageParts.push(part);
      if (slideChanged(slide)) {
        const root = await readXml(zip, part);
        if (!root) throw new Error(t('无法读取需要保存的幻灯片。'));
        await updateBackground(root, part, slide.backgroundOverride);
        if (Boolean(slide.hideMaster) !== Boolean(original.hideMaster)) {
          if (slide.hideMaster) root.setAttribute('showMasterSp', '0');
          else root.removeAttribute('showMasterSp');
        }
        if (Boolean(slide.hidden) !== Boolean(original.hidden)) {
          if (slide.hidden) root.setAttribute('show', '0');
          else root.removeAttribute('show');
        }
        const layoutChanged = slide.layoutPart !== original.layoutPart;
        if (slide.objects !== original.objects || layoutChanged) {
          const relsPart = relationshipPath(part);
          const relations = await readXml(zip, relsPart) ?? createRelationships();
          const priorRelations = Array.from(relations.children);
          if (layoutChanged && slide.layoutPart) {
            const ref = children(relations, 'Relationship').find(item => attr(item, 'Type')?.endsWith('/slideLayout'));
            if (ref) ref.setAttribute('Target', relativeTarget(part, slide.layoutPart));
            else addRelationship(relations, part, slide.layoutPart, ns.r + '/slideLayout');
          }
          for (const group of applySlide(root, slide, ns, { sources: objectCopySources, part, relations, registerPicture, registerChart, discardedCharts })) {
            const drawing = group.diagramPart;
            const diagramPart = drawing && (copy ? copy.related.get(drawing) : !sharedDiagrams.has(drawing) && drawing);
            if (diagramPart) await preserveDiagramExtent(zip, group, diagramPart);
          }
          if (layoutChanged || relations.children.length !== priorRelations.length || priorRelations.some(r => !r.parentNode)) {
            saveXml(zip, relsPart, relations);
          }
        }
        saveXml(zip, part, root);
      }
      await writeReview(part, slide);
      if (copy) addSlideId(part);
      else {
        const id = existing.get(relationship);
        if (!id) throw new Error(t('无法保存某张幻灯片。'));
        ids.push(id);
      }
      continue;
    }
    const slideLayout = slide.layoutPart ?? (layout ??= await addBlankLayout(zip, source, types, directory, ns));
    const part = nextPart(zip, directory + 'slides/slide');
    pageParts.push(part);
    const root = parseXml(`<p:sld ${declarations(ns)}><p:cSld>${slideTree}</p:cSld>${colorMapping}</p:sld>`);
    if (slide.hideMaster || !slide.layoutPart) root.setAttribute('showMasterSp', '0');
    if (slide.hidden) root.setAttribute('show', '0');
    const slideRels = createRelationships();
    await updateBackground(root, part, slide.backgroundOverride, slideRels);
    addRelationship(slideRels, part, slideLayout, ns.r + '/slideLayout');
    applySlide(root, slide, ns, { sources: objectCopySources, part, relations: slideRels, registerPicture, registerChart, discardedCharts });
    saveXml(zip, part, root);
    saveXml(zip, relationshipPath(part), slideRels);
    await writeReview(part, slide);
    override(types, part, 'slide');
    addSlideId(part);
  }
  if (slidesChanged) {
    if (deletedParts.size) {
      for (const part of retainedParts) await removeSlideLinks(zip, part, deletedParts);
      for (const part of deletedParts) await removeSlide(zip, part, types);
    }
    list.replaceChildren(...ids);
    saveXml(zip, mainRelsPart, mainRels);
    const props = await readXml(zip, 'docProps/app.xml');
    const slidesCount = child(props, 'Slides');
    if (props && slidesCount) {
      slidesCount.textContent = String(document.slides.length);
      saveXml(zip, 'docProps/app.xml', props);
    }
  }
  if (hasReview && !slidesChanged) saveXml(zip, mainRelsPart, mainRels);
  if (slidesChanged || sectionsChanged || hasReview) {
    if (slidesChanged || sectionsChanged) writeSections(main, document.slides, ids, ns);
    saveXml(zip, source.mainPart, main);
  }
  if (edit && 'theme' in edit) {
    for (const part of source.themeParts) {
      const theme = await readXml(zip, part);
      if (!theme) throw new Error(t('无法读取文稿主题。'));
      writeTheme(theme, edit.theme);
      saveXml(zip, part, theme);
    }
  } else if (edit && 'master' in edit) {
    const draft = edit.master;
    const sources = await readObjectCopySources(zip, draft.document, draft.source);
    const parts = await prepareLayouts(zip, types, ns, draft, (from, to) => copySlideParts(zip, types, from, to));
    await saveMasterThemes(zip, types, draft.document.slides);
    for (const slide of draft.document.slides) {
      const original = slide.source?.original;
      const isLayout = slide.design?.kind === 'layout';
      const rename = slide.duplicate || slide.name !== original?.name;
      const visibility = !!slide.hideMaster !== !!original?.hideMaster;
      const levelsChanged = !isLayout && slide.bodyLevels !== original?.bodyLevels;
      if (!levelsChanged && !rename && !visibility && slide.backgroundOverride === undefined && slide.objects === original?.objects) continue;
      const part = parts.get(slide)!;
      const root = await readXml(zip, part);
      if (!root || root.localName !== (isLayout ? 'sldLayout' : 'sldMaster')) throw new Error(t('无法保存幻灯片母版。'));
      if (levelsChanged && slide.bodyLevels && original?.bodyLevels) writeBodyLevels(root, original.bodyLevels, slide.bodyLevels, ns);
      if (rename) child(root, 'cSld')!.setAttribute('name', slide.name);
      if (slide.duplicate) {
        root.setAttribute('preserve', '1');
        for (const id of Array.from(root.getElementsByTagNameNS('*', 'creationId'))) {
          const ext = id.parentElement;
          if (ext?.localName === 'ext' && ext.childElementCount === 1) ext.remove();
        }
      }
      if (visibility) root.setAttribute('showMasterSp', slide.hideMaster ? '0' : '1');
      await updateBackground(root, part, slide.backgroundOverride);
      if (slide.objects !== original?.objects) {
        const rels = relationshipPath(part);
        const relations = await readXml(zip, rels) ?? createRelationships();
        applySlide(root, slide, ns, { sources, part, relations, registerPicture, registerChart, discardedCharts });
        saveXml(zip, rels, relations);
      }
      saveXml(zip, part, root);
    }
    await saveFooters(zip, ns, parts, document, pageParts, source.firstNumber ?? 1, source.blankLayout ?? layout);
  }
  const removedParts = await removeUnusedParts(zip, types, directory, discardedCharts, detachedImages);
  if (slidesChanged || hasReview || media.size || chartNumber || removedParts || (edit && 'master' in edit)) saveXml(zip, '[Content_Types].xml', types);
  return zip.generateAsync({ type: 'blob', mimeType: pptxType, compression: 'DEFLATE' });
}
