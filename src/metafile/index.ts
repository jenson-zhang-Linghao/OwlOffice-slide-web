import { decodeImage } from '../image';
import { embeddedBitmap } from './bitmap';
import { readEmfPlusPreview } from './EmfPlusPreview';

const maxBytes = 32 * 1024 * 1024;

export async function decodeMetafile(bytes: Uint8Array, type: 'emf' | 'wmf'): Promise<HTMLImageElement | undefined> {
  if (bytes.length > maxBytes) return;
  if (type === 'emf') {
    const { svg } = readEmfPlusPreview(bytes);
    if (svg) {
      const image = await decodeImage(svg, 'image/svg+xml');
      if (image) return image;
    }
  }
  const bitmap = embeddedBitmap(bytes, type === 'emf');
  if (bitmap) return decodeImage(Uint8Array.from(bitmap.bytes), bitmap.type);
}

// OfficeArtMetafileHeader is preceded by one or two 16-byte image IDs.
export async function readMetafileBlip(bytes: Uint8Array, type: 'emf' | 'wmf', twoIds: boolean) {
  const header = twoIds ? 32 : 16;
  if (bytes.length < header + 34) return;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const expected = view.getUint32(header, true);
  const size = view.getUint32(header + 28, true);
  const compression = view.getUint8(header + 32);
  const start = header + 34;
  if (!expected || expected > maxBytes || size > bytes.length - start) return;
  const content = bytes.subarray(start, start + size);
  if (compression === 0xfe && size === expected) return decodeMetafile(content, type);
  if (compression !== 0 || typeof DecompressionStream === 'undefined') return;
  const buffer = new Uint8Array(expected);
  const stream = new Blob([Uint8Array.from(content)]).stream().pipeThrough(new DecompressionStream('deflate'));
  const reader = stream.getReader();
  let offset = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      if (value.length > buffer.length - offset) {
        await reader.cancel();
        return;
      }
      buffer.set(value, offset);
      offset += value.length;
    }
  } catch {
    return;
  } finally {
    reader.releaseLock();
  }
  if (offset === expected) return decodeMetafile(buffer, type);
}
