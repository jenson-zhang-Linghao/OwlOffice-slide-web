import { t } from './i18n';
import type { Frame, Point, SlideObject } from './model';
import { readCustomGeometry } from './pptx-geometry';

export type Box = Pick<Frame, 'x' | 'y' | 'width' | 'height'>;
type Axis = -1 | 0 | 1;
export interface ResizeHandle { x: Axis; y: Axis; label: string }

export const resizeHandles: readonly ResizeHandle[] = [
  { x: -1, y: -1, get label() { return t('左上角'); } }, { x: 0, y: -1, get label() { return t('上边'); } }, { x: 1, y: -1, get label() { return t('右上角'); } },
  { x: -1, y: 0, get label() { return t('左边'); } }, { x: 1, y: 0, get label() { return t('右边'); } },
  { x: -1, y: 1, get label() { return t('左下角'); } }, { x: 0, y: 1, get label() { return t('下边'); } }, { x: 1, y: 1, get label() { return t('右下角'); } },
];

export function rotatedBounds(frame: Frame): Box {
  const cos = Math.abs(Math.cos(frame.rotation));
  const sin = Math.abs(Math.sin(frame.rotation));
  const width = frame.width * cos + frame.height * sin;
  const height = frame.width * sin + frame.height * cos;
  return { x: frame.x + (frame.width - width) / 2, y: frame.y + (frame.height - height) / 2, width, height };
}

export function selectionFrame(frames: Iterable<Frame>): Frame | undefined {
  let first: Frame | undefined;
  let count = 0;
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity;
  for (const frame of frames) {
    first ??= frame;
    count++;
    const box = rotatedBounds(frame);
    left = Math.min(left, box.x);
    top = Math.min(top, box.y);
    right = Math.max(right, box.x + box.width);
    bottom = Math.max(bottom, box.y + box.height);
  }
  return count > 1 ? { x: left, y: top, width: right - left, height: bottom - top, rotation: 0, flipX: false, flipY: false } : first;
}

export function rotatePoint([x, y]: Point, angle: number): Point {
  const cos = Math.cos(angle);
  const sin = Math.sin(angle);
  return [x * cos - y * sin, x * sin + y * cos];
}

export function resizeFrames(frames: ReadonlyMap<number, Frame>, target: Frame, handle: ResizeHandle,
  offset: Point, keepRatio: boolean): Map<number, Frame> {
  if (!offset[0] && !offset[1]) return new Map(frames);
  const { width, height } = target;
  const [dx, dy] = rotatePoint(offset, -target.rotation);
  const minWidth = Math.min(1, width);
  const minHeight = Math.min(1, height);
  let w = handle.x ? Math.max(minWidth, width + handle.x * dx) : width;
  let h = handle.y ? Math.max(minHeight, height + handle.y * dy) : height;
  // A non-uniform slide-space scale would shear a rotated object. PPTX frames have no shear component.
  const rotatedGroup = frames.size > 1 && Array.from(frames.values()).some((frame) => Math.abs(Math.sin(2 * frame.rotation)) > 1e-7);
  if ((keepRatio || rotatedGroup) && width > 0 && height > 0) {
    const factorX = w / width;
    const factorY = h / height;
    const factor = Math.abs(factorX - 1) >= Math.abs(factorY - 1) ? factorX : factorY;
    const clamped = Math.max(minWidth / width, minHeight / height, factor);
    w = width * clamped;
    h = height * clamped;
  }
  if (frames.size > 1) {
    if (!width) w = 0;
    if (!height) h = 0;
  }
  if (w === width && h === height) return new Map(frames);
  const [cx, cy] = rotatePoint([handle.x * (w - width) / 2, handle.y * (h - height) / 2], target.rotation);
  const resized = { ...target, x: target.x + (width - w) / 2 + cx, y: target.y + (height - h) / 2 + cy, width: w, height: h };
  if (frames.size === 1) return new Map([[frames.keys().next().value!, resized]]);

  const sx = width ? w / width : 1;
  const sy = height ? h / height : 1;
  const next = new Map<number, Frame>();
  for (const [index, frame] of frames) {
    const quarterTurn = Math.abs(Math.sin(frame.rotation)) > Math.abs(Math.cos(frame.rotation));
    const newWidth = frame.width * (quarterTurn ? sy : sx);
    const newHeight = frame.height * (quarterTurn ? sx : sy);
    const centerX = resized.x + (frame.x + frame.width / 2 - target.x) * sx;
    const centerY = resized.y + (frame.y + frame.height / 2 - target.y) * sy;
    next.set(index, { ...frame, x: centerX - newWidth / 2, y: centerY - newHeight / 2, width: newWidth, height: newHeight });
  }
  return next;
}

export function objectWithFrame(object: SlideObject, frame: Frame): SlideObject {
  const original = object.frame;
  const sameSize = original.width === frame.width && original.height === frame.height;
  if (sameSize && original.x === frame.x && original.y === frame.y && original.rotation === frame.rotation &&
    original.flipX === frame.flipX && original.flipY === frame.flipY) return object;
  if (sameSize) return { ...object, frame };
  const x = original.width ? frame.width / original.width : 1;
  const y = original.height ? frame.height / original.height : 1;
  if (object.kind === 'shape' && object.customGeometry) {
    const { paths, textBounds } = readCustomGeometry(object.customGeometry, frame);
    return { ...object, frame, paths, textBounds };
  }
  if (object.kind === 'table') {
    return { ...object, frame,
      grid: { ...object.grid, rows: object.grid.rows.map(band => ({ ...band, size: band.size * y })),
        columns: object.grid.columns.map(band => ({ ...band, size: band.size * x })) },
      cells: object.cells.map((cell) => ({ ...cell, x: cell.x * x, y: cell.y * y, width: cell.width * x, height: cell.height * y })),
      edges: object.edges.map((edge) => ({ ...edge, x1: edge.x1 * x, y1: edge.y1 * y, x2: edge.x2 * x, y2: edge.y2 * y })) };
  }
  return { ...object, frame };
}
