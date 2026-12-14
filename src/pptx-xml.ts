import { t } from './i18n';
import type JSZip from 'jszip';
import { attr, children } from './ooxml';

const relsNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships';
const contentTypePrefix = 'application/vnd.openxmlformats-officedocument.presentationml.';
export const pptxType = contentTypePrefix + 'presentation';
const parser = new DOMParser();
const serializer = new XMLSerializer();

export function parseXml(xml: string) {
  const parsed = parser.parseFromString(xml, 'application/xml');
  if (parsed.querySelector('parsererror')) throw new Error(t('演示文稿包含无法保存的 XML。'));
  return parsed.documentElement;
}

export async function readXml(zip: JSZip, part: string) {
  const xml = await zip.file(part)?.async('string');
  return xml ? parseXml(xml) : undefined;
}

export function saveXml(zip: JSZip, part: string, root: Element) {
  const xml = serializer.serializeToString(root.ownerDocument);
  zip.file(part, xml.startsWith('<?xml ') ? xml : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml);
}

export function element(parent: Element, namespace: string, name: string, attributes: Record<string, string | number> = {}) {
  const node = parent.ownerDocument.createElementNS(namespace, name);
  for (const [key, value] of Object.entries(attributes)) node.setAttribute(key, String(value));
  return node;
}

export function namespaceSet(root: Element) {
  const strict = root.namespaceURI?.startsWith('http://purl.oclc.org/ooxml/');
  const base = strict ? 'http://purl.oclc.org/ooxml/' : 'http://schemas.openxmlformats.org/';
  const segment = strict ? '' : '/2006';
  return { p: root.namespaceURI!, a: base + 'drawingml' + segment + '/main',
    r: base + 'officeDocument' + segment + '/relationships' };
}
export type Namespaces = ReturnType<typeof namespaceSet>;

export function relativeTarget(from: string, to: string) {
  const base = from.split('/').slice(0, -1);
  const path = to.split('/');
  let common = 0;
  while (common < base.length && base[common] === path[common]) common++;
  return '../'.repeat(base.length - common) + path.slice(common).map(encodeURIComponent).join('/');
}

export function nextId(used: Set<number>, start: number, limit: number) {
  let id = start;
  while (used.has(id) && id < limit) id++;
  if (id >= limit) throw new Error(t('演示文稿的对象编号已用完。'));
  used.add(id);
  return id;
}

export function addRelationship(root: Element, from: string, to: string, type: string) {
  return appendRelationship(root, relativeTarget(from, to), type);
}

export function appendRelationship(root: Element, target: string, type: string, mode?: string) {
  const used = new Set(children(root, 'Relationship').map((rel) => attr(rel, 'Id')));
  let slot = 1;
  while (used.has(`rId${slot}`)) slot++;
  const id = `rId${slot}`;
  const node = element(root, relsNamespace, 'Relationship', { Id: id, Type: type, Target: target });
  if (mode) node.setAttribute('TargetMode', mode);
  root.append(node);
  return id;
}

export function createRelationships() {
  return parseXml(`<Relationships xmlns="${relsNamespace}"/>`);
}

export function override(types: Element, part: string, kind: string) {
  types.append(element(types, types.namespaceURI!, 'Override', { PartName: '/' + part, ContentType: contentTypePrefix + kind + '+xml' }));
}

export function nextPart(zip: JSZip, stem: string) {
  let seq = 1;
  while (zip.file(`${stem}${seq}.xml`)) seq++;
  return `${stem}${seq}.xml`;
}

export const slideTree = `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>`;
export const colorMapping = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
export const declarations = (ns: Namespaces) => `xmlns:p="${ns.p}" xmlns:a="${ns.a}" xmlns:r="${ns.r}"`;
