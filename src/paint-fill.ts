import type { Fill, ImageFill } from './model';

const densities = new Set([5, 10, 20, 25, 30, 40, 50, 60, 70, 75, 80, 90]);
const densityOrder = [
  0, 32, 8, 40, 2, 34, 10, 42,
  48, 16, 56, 24, 50, 18, 58, 26,
  12, 44, 4, 36, 14, 46, 6, 38,
  60, 28, 52, 20, 62, 30, 54, 22,
  3, 35, 11, 43, 1, 33, 9, 41,
  51, 19, 59, 27, 49, 17, 57, 25,
  15, 47, 7, 39, 13, 45, 5, 37,
  63, 31, 55, 23, 61, 29, 53, 21,
];
const patterns: Record<string, (x: number, y: number) => boolean> = {
  horz: (_, y) => y === 0, vert: (x) => x === 0,
  ltHorz: (_, y) => y % 4 === 0, ltVert: (x) => x % 4 === 0,
  dkHorz: (_, y) => y % 4 < 2, dkVert: (x) => x % 4 < 2,
  narHorz: (_, y) => y % 2 === 0, narVert: (x) => x % 2 === 0,
  dnDiag: (x, y) => (x - y) % 8 === 0, upDiag: (x, y) => (x + y) % 8 === 0,
  ltDnDiag: (x, y) => (x - y) % 4 === 0, ltUpDiag: (x, y) => (x + y) % 4 === 0,
  dkDnDiag: (x, y) => (x - y + 8) % 4 < 2, dkUpDiag: (x, y) => (x + y) % 4 < 2,
  wdDnDiag: (x, y) => (x - y + 8) % 8 < 3, wdUpDiag: (x, y) => (x + y) % 8 < 3,
  cross: (x, y) => x === 0 || y === 0,
  diagCross: (x, y) => (x - y) % 8 === 0 || (x + y) % 8 === 0,
  smGrid: (x, y) => x % 4 === 0 || y % 4 === 0, lgGrid: (x, y) => x === 0 || y === 0,
  smCheck: (x, y) => (Math.floor(x / 2) + Math.floor(y / 2)) % 2 === 0,
  lgCheck: (x, y) => (x < 4) === (y < 4),
  dotGrid: (x, y) => x % 4 === 0 && y % 4 === 0,
};
export const patternPresets = new Set([...Object.keys(patterns), ...Array.from(densities, (value) => `pct${value}`)]);
const fillTiles = new WeakMap<Fill, HTMLCanvasElement>();

function patternTile(fill: Extract<Fill, { kind: 'pattern' }>) {
  const cached = fillTiles.get(fill);
  if (cached) return cached;
  const tile = document.createElement('canvas');
  tile.width = tile.height = 8;
  const ctx = tile.getContext('2d');
  if (!ctx) return;
  const density = Number(fill.preset.slice(3)) / 100;
  const on = patterns[fill.preset] ?? ((x, y) => densityOrder[y * 8 + x] < density * 64);
  for (let y = 0; y < 8; y++) {
    for (let x = 0; x < 8; x++) {
      ctx.fillStyle = on(x, y) ? fill.foreground : fill.background;
      ctx.fillRect(x, y, 1, 1);
    }
  }
  fillTiles.set(fill, tile);
  return tile;
}

function rectangularGradient(fill: Extract<Fill, { kind: 'path' }>) {
  const cached = fillTiles.get(fill);
  if (cached) return cached;
  const size = 192;
  const surface = document.createElement('canvas');
  surface.width = surface.height = size;
  const ctx = surface.getContext('2d', { willReadFrequently: true });
  if (!ctx) return;
  const gradient = ctx.createLinearGradient(0, 0, size, 0);
  for (const stop of fill.stops) gradient.addColorStop(stop.offset, stop.color);
  ctx.fillStyle = gradient;
  ctx.fillRect(0, 0, size, 1);
  const ramp = ctx.getImageData(0, 0, size, 1).data;
  const pixels = ctx.createImageData(size, size);
  const [left, top, right, bottom] = fill.focus;
  const proximity = (at: number, start: number, end: number) => {
    const low = Math.min(start, (1 + start - end) / 2);
    const high = Math.max(1 - end, (1 + start - end) / 2);
    if (at < low) return at / low;
    if (at > high) return (1 - at) / (1 - high);
    return 1;
  };
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const offset = Math.min(proximity((x + 0.5) / size, left, right), proximity((y + 0.5) / size, top, bottom));
      const index = Math.min(size - 1, Math.floor(offset * size)) * 4;
      pixels.data.set(ramp.subarray(index, index + 4), (y * size + x) * 4);
    }
  }
  ctx.putImageData(pixels, 0, 0);
  fillTiles.set(fill, surface);
  return surface;
}

const tileAlignment: Record<string, [number, number]> = {
  tl: [0, 0], t: [0.5, 0], tr: [1, 0],
  l: [0, 0.5], ctr: [0.5, 0.5], r: [1, 0.5],
  bl: [0, 1], b: [0.5, 1], br: [1, 1],
};

function imagePattern(ctx: CanvasRenderingContext2D, fill: ImageFill, width: number, height: number,
  cropX: number, cropY: number, cropWidth: number, cropHeight: number) {
  const tile = fill.tile!;
  const tileWidth = cropWidth * tile.scaleX;
  const tileHeight = cropHeight * tile.scaleY;
  if (tileWidth < 0.01 || tileHeight < 0.01) return;
  const columns = tile.flip.includes('x') ? 2 : 1;
  const rows = tile.flip.includes('y') ? 2 : 1;
  const pixelWidth = Math.max(1, Math.min(1024, Math.ceil(Math.min(cropWidth, tileWidth))));
  const pixelHeight = Math.max(1, Math.min(1024, Math.ceil(Math.min(cropHeight, tileHeight))));
  let surface = fillTiles.get(fill);
  if (!surface) {
    surface = document.createElement('canvas');
    surface.width = pixelWidth * columns;
    surface.height = pixelHeight * rows;
    const painter = surface.getContext('2d');
    if (!painter) return;
    for (let row = 0; row < rows; row++) {
      for (let column = 0; column < columns; column++) {
        painter.setTransform(column ? -1 : 1, 0, 0, row ? -1 : 1, column * pixelWidth * 2, row * pixelHeight * 2);
        painter.drawImage(fill.image, cropX, cropY, cropWidth, cropHeight, 0, 0, pixelWidth, pixelHeight);
      }
    }
    fillTiles.set(fill, surface);
  }
  const pattern = ctx.createPattern(surface, 'repeat');
  if (!pattern) return;
  const [alignX, alignY] = tileAlignment[tile.alignment] ?? tileAlignment.tl;
  pattern.setTransform(new DOMMatrix([tileWidth / pixelWidth, 0, 0, tileHeight / pixelHeight,
    (width - tileWidth) * alignX + tile.x, (height - tileHeight) * alignY + tile.y]));
  ctx.fillStyle = pattern;
  ctx.fillRect(0, 0, width, height);
}

export function paintImage(ctx: CanvasRenderingContext2D, fill: ImageFill, width: number, height: number) {
  const opacity = fill.opacity ?? 1;
  if (!opacity) return;
  if (opacity === 1) return drawBitmap(ctx, fill, width, height);
  ctx.save();
  ctx.globalAlpha *= opacity;
  drawBitmap(ctx, fill, width, height);
  ctx.restore();
}

function drawBitmap(ctx: CanvasRenderingContext2D, fill: ImageFill, width: number, height: number) {
  const { naturalWidth, naturalHeight } = fill.image;
  const [left, top, right, bottom] = fill.crop;
  const cropWidth = (1 - left - right) * naturalWidth;
  const cropHeight = (1 - top - bottom) * naturalHeight;
  if (cropWidth <= 0 || cropHeight <= 0 || width <= 0 || height <= 0) return;
  const [insetLeft, insetTop, insetRight, insetBottom] = fill.inset;
  if (fill.tile) {
    imagePattern(ctx, fill, width, height, left * naturalWidth, top * naturalHeight, cropWidth, cropHeight);
    return;
  }
  const targetWidth = width * (1 - insetLeft - insetRight);
  const targetHeight = height * (1 - insetTop - insetBottom);
  if (targetWidth <= 0 || targetHeight <= 0) return;
  ctx.drawImage(fill.image, left * naturalWidth, top * naturalHeight, cropWidth, cropHeight,
    width * insetLeft, height * insetTop, targetWidth, targetHeight);
}

export function paintFill(ctx: CanvasRenderingContext2D, fill: Fill, width: number, height: number) {
  if (width <= 0 || height <= 0) return;
  if ((fill.kind === 'linear' || fill.kind === 'path') && fill.fixed) {
    // The current path is already in canvas coordinates. Keep it intact and
    // anchor the gradient to the unrotated bounding box in slide space.
    const { a, b, c, d, e, f } = ctx.getTransform();
    const w = Math.abs(a * width) + Math.abs(c * height);
    const h = Math.abs(b * width) + Math.abs(d * height);
    const x = e + Math.min(0, a * width) + Math.min(0, c * height);
    const y = f + Math.min(0, b * width) + Math.min(0, d * height);
    ctx.save();
    ctx.setTransform(1, 0, 0, 1, x, y);
    paintLocalFill(ctx, fill, w, h);
    ctx.restore();
    return;
  }
  paintLocalFill(ctx, fill, width, height);
}

function paintLocalFill(ctx: CanvasRenderingContext2D, fill: Fill, width: number, height: number) {
  if (fill.kind === 'image') {
    ctx.save();
    ctx.clip();
    paintImage(ctx, fill, width, height);
    ctx.restore();
    return;
  }
  if (fill.kind === 'solid') ctx.fillStyle = fill.color;
  else if (fill.kind === 'pattern') {
    const tile = patternTile(fill);
    const pattern = tile && ctx.createPattern(tile, 'repeat');
    if (!pattern) return;
    ctx.fillStyle = pattern;
  } else if (fill.kind === 'path') {
    if (fill.path === 'rect') {
      const gradient = rectangularGradient(fill);
      if (!gradient) return;
      ctx.save();
      ctx.clip();
      ctx.drawImage(gradient, 0, 0, width, height);
      ctx.restore();
      return;
    }
    const [left, top, right, bottom] = fill.focus;
    const x = (1 + left - right) / 2;
    const y = (1 + top - bottom) / 2;
    const inner = Math.min(0.7, Math.max(0, Math.min(1 - left - right, 1 - top - bottom) / 2));
    // Normalize the axes so a circular gradient stretches with its shape.
    ctx.save();
    ctx.scale(width, height);
    const radius = Math.SQRT1_2 + Math.hypot(x - 0.5, y - 0.5);
    const gradient = ctx.createRadialGradient(x, y, inner, 0.5, 0.5, radius);
    for (const stop of [...fill.stops].reverse()) gradient.addColorStop(1 - stop.offset, stop.color);
    ctx.fillStyle = gradient;
    ctx.fill();
    ctx.restore();
    return;
  } else {
    const x = Math.cos(fill.angle) * (fill.scaled ? width : 1);
    const y = Math.sin(fill.angle) * (fill.scaled ? height : 1);
    const magnitude = Math.hypot(x, y) || 1;
    const span = (Math.abs(x) * width + Math.abs(y) * height) / (2 * magnitude ** 2);
    const gradient = ctx.createLinearGradient(width / 2 - x * span, height / 2 - y * span,
      width / 2 + x * span, height / 2 + y * span);
    for (const stop of fill.stops) gradient.addColorStop(stop.offset, stop.color);
    ctx.fillStyle = gradient;
  }
  ctx.fill();
}
