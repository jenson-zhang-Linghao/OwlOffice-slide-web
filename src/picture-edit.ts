import type { Frame, Insets, Picture, Point, SlideObject } from './model';
import { rotatePoint, type ResizeHandle } from './object-resize';
import { centeredCrop } from './slide-design';

export type Photo = Picture & SlideObject;

export function canCrop(object?: SlideObject): object is Photo {
  if (object?.kind !== 'picture' || object.fill.tile || object.fill.inset.some(Boolean)) return false;
  const [l, t, r, b] = object.fill.crop;
  return object.frame.width > 0 && object.frame.height > 0 && 1 - l - r > 0.00001 && 1 - t - b > 0.00001;
}

function localVector(frame: Frame, x: number, y: number): Point {
  return [frame.flipX ? -x : x, frame.flipY ? -y : y];
}

// Move the crop boundary while keeping the underlying bitmap fixed in slide space.
function reframe(photo: Photo, crop: Insets): Photo {
  const { frame, fill } = photo;
  const [l, t, r, b] = fill.crop;
  const w = frame.width / (1 - l - r), h = frame.height / (1 - t - b);
  const [left, top, right, bottom] = crop;
  const width = w * (1 - left - right), height = h * (1 - top - bottom);
  const [dx, dy] = rotatePoint(localVector(frame, (left - l - right + r) * w / 2, (top - t - bottom + b) * h / 2), frame.rotation);
  return { ...photo, fill: { ...fill, crop }, frame: { ...frame, width, height,
    x: frame.x + (frame.width - width) / 2 + dx, y: frame.y + (frame.height - height) / 2 + dy } };
}

export function resetCrop(photo: Photo) {
  return photo.fill.crop.some(Boolean) ? reframe(photo, [0, 0, 0, 0]) : photo;
}

export function fillCrop(photo: Photo): Photo {
  const { naturalWidth, naturalHeight } = photo.fill.image;
  const crop = centeredCrop(photo.frame, naturalWidth, naturalHeight);
  if (crop.every((value, i) => Math.abs(value - photo.fill.crop[i]) < 1e-8)) return photo;
  return { ...photo, fill: { ...photo.fill, crop } };
}

function adjustAxis(start: number, end: number, extent: number, delta: number, side: number) {
  const visible = 1 - start - end;
  const change = delta * visible / extent;
  const minimum = Math.min(visible, Math.max(0.00003, visible / extent));
  // Imported negative margins are intentional padding. Do not remove them on the untouched axis.
  if (!change) return [start, end];
  if (side < 0) return [Math.max(Math.min(0, start), Math.min(start + change, 1 - end - minimum)), end];
  if (side > 0) return [start, Math.max(Math.min(0, end), Math.min(end - change, 1 - start - minimum))];
  const shift = Math.max(-Math.max(0, start), Math.min(Math.max(0, end), -change));
  return [start + shift, end - shift];
}

export function dragCrop(photo: Photo, offset: Point, handle?: ResizeHandle): Photo {
  const { frame, fill } = photo;
  const [x, y] = localVector(frame, ...rotatePoint(offset, -frame.rotation));
  const [sx, sy] = localVector(frame, handle?.x ?? 0, handle?.y ?? 0);
  const [l, t, r, b] = fill.crop;
  const [left, right] = adjustAxis(l, r, frame.width, handle && !sx ? 0 : x, sx);
  const [top, bottom] = adjustAxis(t, b, frame.height, handle && !sy ? 0 : y, sy);
  const crop: Insets = [left, top, right, bottom];
  if (crop.every((value, i) => Math.abs(value - fill.crop[i]) < 1e-10)) return photo;
  return handle ? reframe(photo, crop) : { ...photo, fill: { ...fill, crop } };
}
