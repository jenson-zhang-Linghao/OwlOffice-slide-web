import type JSZip from 'jszip';
import type { EditableSlide } from './edit-session';
import type { PptxSlideSource } from './pptx';
import { t } from './i18n';
import { attr, child, children, relationshipId, relationshipPath, resolvePart } from './ooxml';
import { addRelationship, createRelationships, declarations, element, nextId,
  override, parseXml, readXml, saveXml, slideTree, type Namespaces } from './pptx-xml';

export type CopyPart = (from: string, to: string) => Promise<unknown>;

async function createMaster(zip: JSZip, types: Element, ns: Namespaces, slide: EditableSlide, copy: CopyPart) {
  const part = slide.design!.owner, from = slide.source!.part;
  if (zip.file(part)) throw new Error(t('无法保存幻灯片母版。'));
  if (slide.design!.freshMaster) {
    const donor = await readXml(zip, from);
    const root = parseXml(`<p:sldMaster ${declarations(ns)} preserve="1">
      <p:cSld>${slideTree}</p:cSld><p:sldLayoutIdLst/></p:sldMaster>`);
    const map = child(donor, 'clrMap');
    root.insertBefore(map?.cloneNode(true) ?? element(root, ns.p, 'p:clrMap', {
      bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2', accent1: 'accent1', accent2: 'accent2',
      accent3: 'accent3', accent4: 'accent4', accent5: 'accent5', accent6: 'accent6', hlink: 'hlink', folHlink: 'folHlink',
    }), child(root, 'sldLayoutIdLst')!);
    const styles = child(donor, 'txStyles');
    if (styles) root.append(styles.cloneNode(true));
    const rels = createRelationships();
    const theme = children(await readXml(zip, relationshipPath(from)), 'Relationship')
      .find(r => attr(r, 'Type')?.endsWith('/theme'));
    const target = resolvePart(from, attr(theme, 'Target') ?? '');
    if (theme && target) addRelationship(rels, part, target, ns.r + '/theme');
    saveXml(zip, part, root);
    saveXml(zip, relationshipPath(part), rels);
    override(types, part, 'slideMaster');
  } else {
    await copy(from, part);
    const root = await readXml(zip, part);
    const rels = await readXml(zip, relationshipPath(part));
    if (!root || !rels) throw new Error(t('无法保存幻灯片母版。'));
    // Rebuild layout links from the draft, including pending additions and deletions.
    child(root, 'sldLayoutIdLst')?.replaceChildren();
    for (const link of children(rels, 'Relationship')) {
      if (attr(link, 'Type')?.endsWith('/slideLayout')) link.remove();
    }
    saveXml(zip, part, root);
    saveXml(zip, relationshipPath(part), rels);
  }
}

export async function prepareMasterRoots(zip: JSZip, types: Element, ns: Namespaces, main: string,
  presentation: Element, roots: EditableSlide[], discarded: PptxSlideSource[], ids: Set<number>, copy: CopyPart) {
  const removed = discarded.filter(s => s.original.design?.kind === 'master');
  const deleting = new Set<string>();
  if (!roots.length || removed.some(m => m.original.design?.uses)) throw new Error(t('无法删除正在使用或仅剩的母版。'));
  if (!roots.some(s => s.duplicate) && !removed.length) return deleting;
  const path = relationshipPath(main);
  const rels = await readXml(zip, path);
  const list = child(presentation, 'sldMasterIdLst');
  if (!list || !rels) throw new Error(t('无法保存幻灯片母版。'));
  const links = new Map(children(rels, 'Relationship').filter(r => attr(r, 'Type')?.endsWith('/slideMaster'))
    .map(r => [resolvePart(main, attr(r, 'Target') ?? ''), r]));
  const entries = new Map(children(list, 'sldMasterId').map(e => [relationshipId(e), e]));
  for (const old of removed) {
    const link = links.get(old.part);
    if (!link) throw new Error(t('无法保存幻灯片母版。'));
    entries.get(attr(link, 'Id'))?.remove();
    link.remove();
    for (const item of discarded) if (item.original.design?.owner === old.part) deleting.add(item.part);
  }
  let previous: Element | undefined;
  for (const master of roots) {
    const owner = master.design!.owner;
    if (!master.duplicate) {
      previous = entries.get(attr(links.get(owner), 'Id'));
      continue;
    }
    await createMaster(zip, types, ns, master, copy);
    const id = addRelationship(rels, main, owner, ns.r + '/slideMaster');
    const entry = element(list, ns.p, 'p:sldMasterId', { id: nextId(ids, 0x80000000, 0xffffffff) });
    entry.setAttributeNS(ns.r, 'r:id', id);
    list.insertBefore(entry, previous ? previous.nextSibling : list.firstChild);
    previous = entry;
  }
  saveXml(zip, path, rels);
  saveXml(zip, main, presentation);
  return deleting;
}

export async function removeMasterParts(zip: JSZip, types: Element, removed: Set<string>) {
  // A damaged or unparsed layout may still reference the master. Reject a partial deletion.
  const themes = new Set<string>(), referenced = new Set<string>();
  for (const file of zip.file(/\.rels$/)) {
    const from = file.name.replace(/(^|\/)_rels\//, '$1').slice(0, -5);
    for (const link of children(await readXml(zip, file.name), 'Relationship')) {
      if (attr(link, 'TargetMode')?.toLowerCase() === 'external') continue;
      const target = resolvePart(from, attr(link, 'Target') ?? '');
      if (!target) continue;
      if (!removed.has(from)) referenced.add(target);
      else if (attr(link, 'Type')?.endsWith('/theme')) themes.add(target);
    }
  }
  for (const part of removed) if (referenced.has(part)) throw new Error(t('无法删除正在使用或仅剩的母版。'));
  for (const theme of themes) if (!referenced.has(theme)) removed.add(theme);
  for (const part of removed) {
    zip.remove(part);
    zip.remove(relationshipPath(part));
  }
  for (const node of children(types, 'Override')) if (removed.has(attr(node, 'PartName')?.slice(1) ?? '')) node.remove();
}
