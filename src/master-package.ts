import type JSZip from 'jszip';
import type { EditablePresentation, EditableSlide } from './edit-session';
import type { PptxSource } from './pptx';
import { t } from './i18n';
import { prepareMasterRoots, removeMasterParts, type CopyPart } from './master-roots';
import { themeChanged, writeMasterTheme } from './themes';
import { attr, child, children, number, relationshipId, relationshipPath, resolvePart } from './ooxml';
import { addRelationship, colorMapping, createRelationships, declarations, element, nextId, nextPart,
  override, parseXml, readXml, relativeTarget, saveXml, slideTree, type Namespaces } from './pptx-xml';

export interface MasterDraft { document: EditablePresentation; source: PptxSource }

// Allocate copies before any originals are edited or removed. A copy retains its own
// XML (including placeholder definitions) and the object edits visible when copied.
export async function prepareLayouts(zip: JSZip, types: Element, ns: Namespaces, draft: MasterDraft,
  copy: CopyPart) {
  const parts = new Map<EditableSlide, string>();
  const slides = draft.document.slides;
  const existing = new Set(slides.flatMap(s => s.source && !s.duplicate ? [s.source.part] : []));
  const discarded = draft.source.slides.filter(s => !existing.has(s.part));
  const removed = discarded.filter(s => s.original.design?.kind === 'layout');
  const roots = slides.filter(s => s.design?.kind === 'master');
  const ids = new Set<number>();
  const directory = draft.source.mainPart.slice(0, draft.source.mainPart.lastIndexOf('/') + 1);
  for (const slide of slides) {
    if (slide.source && !slide.duplicate) parts.set(slide, slide.source.part);
  }
  if (parts.size === slides.length && !discarded.length) return parts;
  const presentation = await readXml(zip, draft.source.mainPart);
  for (const item of children(child(presentation, 'sldMasterIdLst'), 'sldMasterId')) ids.add(number(item, 'id'));
  const masters = new Map<string, Element>();
  if (!presentation) throw new Error(t('无法保存幻灯片母版。'));
  for (const master of roots.filter(s => !s.duplicate)) {
    const part = master.design!.owner;
    const root = await readXml(zip, part);
    if (root?.localName !== 'sldMaster') throw new Error(t('无法保存幻灯片母版。'));
    masters.set(part, root);
    for (const entry of children(child(root, 'sldLayoutIdLst'), 'sldLayoutId')) ids.add(number(entry, 'id'));
  }

  const deleting = await prepareMasterRoots(zip, types, ns, draft.source.mainPart, presentation, roots, discarded, ids, copy);
  for (const master of roots.filter(s => s.duplicate)) {
    const owner = master.design!.owner;
    parts.set(master, owner);
    masters.set(owner, (await readXml(zip, owner))!);
  }

  // Copy all layout sources before altering any family. A donor can be deleted in the same edit.
  const copies = new Map<EditableSlide, string>();
  for (const layout of slides) {
    if (layout.design?.kind !== 'layout' || !layout.duplicate || !layout.source) continue;
    const part = nextPart(zip, directory + 'slideLayouts/slideLayout');
    await copy(layout.source.part, part);
    const path = relationshipPath(part);
    const back = await readXml(zip, path) ?? createRelationships();
    const parent = children(back, 'Relationship').find(r => attr(r, 'Type')?.endsWith('/slideMaster'));
    if (parent) parent.setAttribute('Target', relativeTarget(part, layout.design.owner));
    else addRelationship(back, part, layout.design.owner, ns.r + '/slideMaster');
    saveXml(zip, path, back);
    copies.set(layout, part);
  }
  for (const [owner, root] of masters) {
    const layouts = slides.filter(s => s.design?.owner === owner && s.design.kind === 'layout');
    const deleted = removed.filter(s => s.original.design?.owner === owner);
    if (!deleted.length && layouts.every(s => parts.has(s))) continue;
    const relsPath = relationshipPath(owner);
    const rels = await readXml(zip, relsPath) ?? createRelationships();
    let list = child(root, 'sldLayoutIdLst');
    if (!list) {
      list = element(root, ns.p, 'p:sldLayoutIdLst');
      root.insertBefore(list, child(root, 'transition') ?? child(root, 'timing') ?? child(root, 'hf')
        ?? child(root, 'txStyles') ?? child(root, 'extLst') ?? null);
    }
    const links = new Map(children(rels, 'Relationship').filter(r => attr(r, 'Type')?.endsWith('/slideLayout'))
      .map(rel => [resolvePart(owner, attr(rel, 'Target') ?? ''), rel]));
    const entries = new Map(children(list, 'sldLayoutId').map(entry => [relationshipId(entry), entry]));
    let previous: Element | undefined;
    for (const layout of layouts) {
      const oldPart = parts.get(layout);
      if (oldPart) {
        previous = entries.get(attr(links.get(oldPart), 'Id'));
        continue;
      }
      const part = copies.get(layout) ?? nextPart(zip, directory + 'slideLayouts/slideLayout');
      if (!layout.source) {
        const xml = parseXml(`<p:sldLayout ${declarations(ns)} type="cust" preserve="1">
          <p:cSld>${slideTree}</p:cSld>${colorMapping}</p:sldLayout>`);
        xml.setAttribute('type', layout.design?.layoutType ?? 'cust');
        const back = createRelationships();
        addRelationship(back, part, owner, ns.r + '/slideMaster');
        saveXml(zip, part, xml);
        saveXml(zip, relationshipPath(part), back);
        override(types, part, 'slideLayout');
      }
      const id = addRelationship(rels, owner, part, ns.r + '/slideLayout');
      const entry = element(list, ns.p, 'p:sldLayoutId', { id: nextId(ids, 0x80000000, 0xffffffff) });
      entry.setAttributeNS(ns.r, 'r:id', id);
      list.insertBefore(entry, previous ? previous.nextSibling : list.firstChild);
      previous = entry;
      parts.set(layout, part);
    }
    for (const item of deleted) {
      const link = links.get(item.part);
      if (!layouts.length || item.original.design?.uses || !link) throw new Error(t('无法删除正在使用或仅剩的版式。'));
      entries.get(attr(link, 'Id'))?.remove();
      link.remove();
      zip.remove(item.part);
      zip.remove(relationshipPath(item.part));
      children(types, 'Override').find(n => attr(n, 'PartName') === '/' + item.part)?.remove();
    }
    saveXml(zip, owner, root);
    saveXml(zip, relsPath, rels);
  }
  if (deleting.size) await removeMasterParts(zip, types, deleting);
  return parts;
}

// A theme can belong to several masters, notes, or the presentation itself.
// Clone beside the original to preserve relative image and effect references.
export async function saveMasterThemes(zip: JSZip, types: Element, slides: EditableSlide[]) {
  const edits = slides.flatMap(slide => {
    const before = slide.source?.original.masterTheme, after = slide.masterTheme;
    return slide.design?.kind === 'master' && before && after && themeChanged(before, after)
      ? [{ owner: slide.design.owner, before, after }] : [];
  });
  if (!edits.length) return;
  const references = new Map(edits.map(edit => [edit.before.part, 0]));
  for (const file of zip.file(/\.rels$/)) {
    const from = file.name.replace(/(^|\/)_rels\//, '$1').slice(0, -5);
    for (const rel of children(await readXml(zip, file.name), 'Relationship')) {
      if (attr(rel, 'TargetMode')?.toLowerCase() === 'external') continue;
      const target = resolvePart(from, attr(rel, 'Target') ?? '');
      if (target && references.has(target)) references.set(target, references.get(target)! + 1);
    }
  }
  for (const { owner, before, after } of edits) {
    const part = before.part, theme = await readXml(zip, part);
    if (theme?.localName !== 'theme') throw new Error(t('无法读取文稿主题。'));
    writeMasterTheme(theme, before, after);
    let destination = part;
    const users = references.get(part)!;
    if (users > 1) {
      const rels = await readXml(zip, relationshipPath(owner));
      const link = children(rels, 'Relationship').find(r => attr(r, 'Type')?.endsWith('/theme') &&
        resolvePart(owner, attr(r, 'Target') ?? '') === part);
      if (!rels || !link) throw new Error(t('无法读取文稿主题。'));
      destination = nextPart(zip, part.slice(0, part.lastIndexOf('/') + 1) + 'theme');
      const related = zip.file(relationshipPath(part));
      if (related) zip.file(relationshipPath(destination), await related.async('uint8array'));
      types.append(element(types, types.namespaceURI!, 'Override', { PartName: '/' + destination,
        ContentType: 'application/vnd.openxmlformats-officedocument.theme+xml' }));
      link.setAttribute('Target', relativeTarget(owner, destination));
      saveXml(zip, relationshipPath(owner), rels);
      references.set(part, users - 1);
    }
    saveXml(zip, destination, theme);
  }
}
