// Adapted from OwlOffice Word (MIT). See public/owloffice-word-metafile-license.txt.

function encodedImage(bytes: Uint8Array): string | undefined {
  if (bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) return 'image/png';
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xd8) return 'image/jpeg';
}

function bmpFile(dib: Uint8Array, pixelOffset: number) {
  const file = new Uint8Array(14 + dib.length);
  const header = new DataView(file.buffer);
  header.setUint16(0, 0x4d42, true);
  header.setUint32(2, file.length, true);
  header.setUint32(10, 14 + pixelOffset, true);
  file.set(dib, 14);
  return { bytes: file, type: 'image/bmp' };
}

interface Bitmap { bytes: Uint8Array; type: string }

export function embeddedBitmap(bytes: Uint8Array, emf: boolean): Bitmap | undefined {
  const type = encodedImage(bytes);
  if (type) return { bytes, type };
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u32 = (offset: number) => view.getUint32(offset, true);
  let best: { start: number; size: number; pixelOffset: number; pixels: number } | undefined;
  const consider = (start: number, limit: number) => {
    if (limit - start < 40 || u32(start) !== 40 || view.getUint16(start + 12, true) !== 1) return;
    const width = view.getInt32(start + 4, true);
    const height = Math.abs(view.getInt32(start + 8, true));
    const bitCount = view.getUint16(start + 14, true);
    const compression = u32(start + 16);
    if (width < 1 || width > 8000 || height < 1 || height > 8000 ||
      ![1, 4, 8, 16, 24, 32].includes(bitCount) || (compression !== 0 && compression !== 3)) return;
    const pixelOffset = 40 + (bitCount <= 8 ? (u32(start + 32) || 2 ** bitCount) * 4 : compression === 3 ? 12 : 0);
    const size = pixelOffset + Math.ceil(bitCount * width / 32) * 4 * height;
    if (start + size > limit || (best && best.pixels >= width * height)) return;
    best = { start, size, pixelOffset, pixels: width * height };
  };
  if (emf) {
    for (let at = 0; at + 8 <= bytes.length;) {
      const kind = u32(at);
      const length = u32(at + 4);
      if (length < 8 || at + length > bytes.length || kind === 14) break;
      if (kind === 81 && length >= 80) {
        const infoOffset = u32(at + 48);
        const infoLength = u32(at + 52);
        const offset = u32(at + 56);
        const count = u32(at + 60);
        if (count > 0 && offset + count <= length) {
          const image = bytes.subarray(at + offset, at + offset + count);
          const mime = encodedImage(image);
          if (mime) return { bytes: image, type: mime };
          if (infoLength >= 40 && infoOffset + infoLength <= length && infoOffset + infoLength === offset) {
            consider(at + infoOffset, at + offset + count);
          }
        }
      }
      at += length;
    }
  }
  // Old WMF exports can embed a DIB at any record offset.
  for (let at = 0; at + 40 <= bytes.length; at++) {
    if (bytes[at] === 40) consider(at, bytes.length);
  }
  return best && bmpFile(bytes.subarray(best.start, best.start + best.size), best.pixelOffset);
}
