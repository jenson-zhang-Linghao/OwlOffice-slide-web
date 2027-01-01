import { readPictureFile } from './image';
import { t } from './i18n';
import type { Fill, ImageFill } from './model';
import { paintFill } from './paint-fill';

export function transparency(color: string) {
  const match = /^rgba\([^,]+,[^,]+,[^,]+,\s*([\d.]+)/i.exec(color);
  return match ? Math.round(100 * (1 - Number(match[1]))) : 0;
}

export function solidColor(hex: string, percent: number) {
  if (!percent) return hex.toUpperCase();
  const channels = [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16));
  return `rgba(${channels.join(',')},${(100 - percent) / 100})`;
}

export function textureTile(index: number) {
  const canvas = document.createElement('canvas');
  canvas.width = canvas.height = 128;
  const ctx = canvas.getContext('2d')!;
  const pixels = ctx.createImageData(128, 128);
  const base = [[206, 214, 218], [242, 229, 195], [223, 190, 147]][index];
  let seed = 281;
  for (let y = 0; y < 128; y++) for (let x = 0; x < 128; x++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const noise = (seed / 4294967296 - .5) * 22;
    const u = x * Math.PI / 64, v = y * Math.PI / 64;
    const shade = index === 0 ? 12 * Math.cos(32 * u) + 9 * Math.sin(32 * v)
      : index === 1 ? 4 * Math.sin(2 * u + Math.cos(v)) + 3 * Math.cos(3 * v + u)
      : 10 * Math.sin(16 * v + 2 * Math.cos(u + Math.sin(v))) + 5 * Math.sin(32 * v + 3 * Math.sin(u));
    const at = (y * 128 + x) * 4;
    for (let i = 0; i < 3; i++) pixels.data[at + i] = base[i] + noise + shade;
    pixels.data[at + 3] = 255;
  }
  ctx.putImageData(pixels, 0, 0);
  return canvas;
}

// Legacy PPT does not encode destination insets or DrawingML pattern names.
export async function backgroundBitmap(width: number, height: number, fill: Fill): Promise<ImageFill> {
  const canvas = document.createElement('canvas');
  const scale = Math.min(1, 2400 / Math.max(width, height));
  canvas.width = Math.max(1, Math.round(width * scale));
  canvas.height = Math.max(1, Math.round(height * scale));
  const ctx = canvas.getContext('2d')!;
  ctx.scale(canvas.width / width, canvas.height / height);
  ctx.rect(0, 0, width, height);
  paintFill(ctx, fill.kind === 'image' ? { ...fill, opacity: 1 } : fill, width, height);
  return { ...await canvasPicture(canvas), opacity: fill.kind === 'image' ? fill.opacity : undefined };
}

export const defaultTile = { scaleX: 1, scaleY: 1, x: 0, y: 0, alignment: 'tl', flip: 'none' };

export async function canvasPicture(canvas: HTMLCanvasElement): Promise<ImageFill> {
  const blob = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve));
  if (!blob) throw new Error(t('纹理生成失败。'));
  const picture = await readPictureFile(new File([blob], 'background.png', { type: 'image/png' }));
  return { kind: 'image', ...picture, crop: [0, 0, 0, 0], inset: [0, 0, 0, 0] };
}
