import { t } from './i18n';
import JSZip from 'jszip';
import { decodeImage } from './image';

export const emu = (value: number) => value / 9525;
export const attr = (node: Element | undefined, name: string) => node?.getAttribute(name) ?? undefined;
export const number = (node: Element | undefined, name: string, fallback = 0) => {
  const value = attr(node, name);
  const parsed = value === undefined ? NaN : Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
};
export const child = (node: Element | undefined, name: string) =>
  Array.from(node?.children ?? []).find((element) => element.localName === name);
export const children = (node: Element | undefined, name: string) =>
  Array.from(node?.children ?? []).filter((element) => element.localName === name);
export const relationshipId = (node: Element, name = 'id') =>
  Array.from(node.attributes).find((attribute) => attribute.localName === name &&
    attribute.namespaceURI?.endsWith('/relationships'))?.value;
export const isTrue = (value: string | undefined) => value === '1' || value === 'true';

export function percent(node: Element | undefined, name: string, fallback = 0) {
  const raw = attr(node, name);
  if (raw === undefined) return fallback;
  const value = parseFloat(raw);
  return Number.isFinite(value) ? value / (raw.endsWith('%') ? 100 : 100000) : fallback;
}

export function resolvePart(source: string, target: string): string | undefined {
  if (/^[\\/]{2}|^[\w+.-]+:/.test(target)) return;
  const base = new URL(source, 'https://package.invalid/');
  try {
    return decodeURIComponent(new URL(target, base).pathname.slice(1));
  } catch {
    return undefined;
  }
}

export function relationshipPath(part: string): string {
  const index = part.lastIndexOf('/') + 1;
  return `${part.slice(0, index)}_rels/${part.slice(index)}.rels`;
}

interface Relationship {
  type: string;
  target: string;
}

export class PptxPackage {
  private readonly xmlParts = new Map<string, Promise<Element | undefined>>();
  private readonly relationshipParts = new Map<string, Promise<Map<string, Relationship>>>();
  private readonly images = new Map<string, Promise<HTMLImageElement | undefined>>();

  private constructor(private readonly zip: JSZip) {}

  static async open(data: ArrayBuffer): Promise<PptxPackage> {
    try {
      return new PptxPackage(await JSZip.loadAsync(data));
    } catch {
      throw new Error(t('无法读取文件。请选择有效的 .pptx 文件。'));
    }
  }

  xml(path: string): Promise<Element | undefined> {
    if (!this.xmlParts.has(path)) this.xmlParts.set(path, this.readXml(path));
    return this.xmlParts.get(path)!;
  }

  private async readXml(path: string) {
    const source = await this.zip.file(path)?.async('string');
    if (!source) return;
    const result = new DOMParser().parseFromString(source, 'application/xml');
    return result.querySelector('parsererror') ? undefined : result.documentElement;
  }

  relationships(part: string): Promise<Map<string, Relationship>> {
    if (!this.relationshipParts.has(part)) this.relationshipParts.set(part, this.readRelationships(part));
    return this.relationshipParts.get(part)!;
  }

  private async readRelationships(part: string) {
    const entries = children(await this.xml(part ? relationshipPath(part) : '_rels/.rels'), 'Relationship');
    const relationships = new Map<string, Relationship>();
    for (const entry of entries) {
      const id = attr(entry, 'Id');
      const type = attr(entry, 'Type')?.split('/').at(-1);
      const target = attr(entry, 'Target');
      if (!id || !type || !target || attr(entry, 'TargetMode')?.toLowerCase() === 'external') continue;
      const resolved = resolvePart(part, target);
      if (resolved) relationships.set(id, { type, target: resolved });
    }
    return relationships;
  }

  async related(part: string, type: string) {
    return Array.from((await this.relationships(part)).values()).find((relation) => relation.type === type)?.target;
  }

  image(path: string): Promise<HTMLImageElement | undefined> {
    if (!this.images.has(path)) this.images.set(path, this.readImage(path));
    return this.images.get(path)!;
  }

  private async readImage(path: string) {
    const extension = path.split('.').at(-1)?.toLowerCase();
    if (extension === 'emf' || extension === 'wmf') {
      const data = await this.zip.file(path)?.async('uint8array');
      if (data) return (await import('./metafile')).decodeMetafile(data, extension);
      return;
    }
    const types: Record<string, string> = {
      jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif',
      webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml',
    };
    const type = extension && types[extension];
    const data = type && await this.zip.file(path)?.async('arraybuffer');
    if (data && type) return decodeImage(data, type);
  }
}
