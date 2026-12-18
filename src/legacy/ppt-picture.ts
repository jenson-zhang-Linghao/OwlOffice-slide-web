import type { ImageFill } from '../model';
import { concat, longs } from './ppt-binary';
import { field, RecordType as R, type PptRecord } from './ppt-records';
import { patchTags, tagData } from './ppt-text-tags';

const mask = 'OWLOFFICE_MASK_1';

// Some readers ignore cropFrom* on a shape's picture fill. Give them the visible
// area as a bitmap, while leaving the shape itself and the original image editable.
export function croppedPreview({ image, crop }: ImageFill) {
  if (!crop.some(Boolean) || typeof document === 'undefined' || !image.naturalWidth || !image.naturalHeight) return;
  const [l, t, r, b] = crop;
  const width = (1 - l - r) * image.naturalWidth, height = (1 - t - b) * image.naturalHeight;
  if (!(width > 0 && height > 0)) return;
  const scale = Math.min(1, 2048 / Math.max(width, height));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(width * scale));
  canvas.height = Math.max(1, Math.round(height * scale));
  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  ctx.drawImage(image, l * image.naturalWidth, t * image.naturalHeight, width, height, 0, 0, canvas.width, canvas.height);
  const png = canvas.toDataURL('image/png').split(',')[1];
  if (png) return { extension: 'png' as const, data: Uint8Array.from(atob(png), c => c.charCodeAt(0)).buffer };
}

export function writeMask(parent: PptRecord | undefined, image?: { original: number; fill: number; originalUid: Uint8Array; fillUid: Uint8Array }) {
  const data = image && concat([longs(image.original, image.fill), image.originalUid, image.fillUid]);
  return patchTags(parent, R.ClientData, new Map([[mask, data]]));
}

// Only restore a picture if the fill still matches and its original BLIP hasn't been replaced.
export function maskedSource(parent: PptRecord | undefined, fill: number | undefined, uid: (id: number) => Uint8Array | undefined) {
  if (!fill) return;
  const tag = tagData(parent, mask);
  if (tag?.bytes.length !== 40 || field(tag, 4) !== fill) return;
  const index = field(tag, 0)!;
  const matches = (bytes: Uint8Array | undefined, offset: number) =>
    bytes?.length === 16 && bytes.every((v, i) => v === tag.bytes[i + offset]);
  if (matches(uid(index), 8) && matches(uid(fill), 24)) return index;
}
