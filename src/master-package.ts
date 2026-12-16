import type JSZip from 'jszip';
import type { EditablePresentation, EditableSlide } from './edit-session';
import type { PptxSource } from './pptx';
import { t } from './i18n';
import { attr, child, children, number, relationshipId, relationshipPath, resolvePart } from './ooxml';
import { addRelationship, colorMapping, createRelationships, declarations, element, nextId, nextPart,
  override, parseXml, readXml, saveXml, slideTree, type Namespaces } from './pptx-xml';

export interface MasterDraft { document: EditablePresentation; source: PptxSource }

// Allocate copies before any originals are edited or removed. A copy retains its own
// XML (including placeholder definitions) and the object edits visible when copied.
export async function prepareLayouts(zip: JSZip, types: Element, ns: Namespaces, draft: MasterDraft,
  copy: (from: string, to: string) => Promise<unknown>) {
  const parts = new Map<EditableSlide, string>();
  const slides = draft.document.slides;
  const existing = new Set(slides.flatMap(s => s.source && !s.duplicate ? [s.source.part] : []));
  const removed = draft.source.slides.filter(s => s.original.design?.kind === 'layout' && !existing.has(s.part));
  const ids = new Set<number>();
  const directory = draft.source.mainPart.slice(0, draft.source.mainPart.lastIndexOf('/') + 1);
  for (const slide of slides) {
    if (slide.source && !slide.duplicate) parts.set(slide, slide.source.part);
  }
  if (parts.size === slides.length && !removed.length) return parts;
  const presentation = await readXml(zip, draft.source.mainPart);
  for (const item of children(child(presentation, 'sldMasterIdLst'), 'sldMasterId')) ids.add(number(item, 'id'));
  const masters = new Map<string, Element>();
  for (const master of slides.filter(s => s.design?.kind === 'master')) {
    const part = master.design!.owner;
    const root = await readXml(zip, part);
    if (root?.localName !== 'sldMaster') throw new Error(t('无法保存幻灯片母版。'));
    masters.set(part, root);
    for (const entry of children(child(root, 'sldLayoutIdLst'), 'sldLayoutId')) ids.add(number(entry, 'id'));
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
      const part = nextPart(zip, directory + 'slideLayouts/slideLayout');
      if (layout.source) {
        await copy(layout.source.part, part);
      } else {
        const xml = parseXml(`<p:sldLayout ${declarations(ns)} type="cust" preserve="1">
          <p:cSld>${slideTree}</p:cSld>${colorMapping}</p:sldLayout>`);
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
  return parts;
}
