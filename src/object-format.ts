import { t } from './i18n';
import type { Frame, Point, Presentation } from './model';
import { resizeFrames, rotatedBounds, selectionFrame, type Box } from './object-resize';
import { frameCenter, rotateFrames, rotationAngle } from './object-rotation';

export const unitsPerCm = 96 / 2.54;
export type Dimension = 'x' | 'y' | 'width' | 'height' | 'rotation';
type Frames = ReadonlyMap<number, Frame>;

export function setDimension(frames: Frames, field: Dimension, value: number, lock: boolean): Frames {
  const target = selectionFrame(frames.values());
  if (!target || !Number.isFinite(value)) return frames;
  if (field === 'rotation') return rotateFrames(frames, frameCenter(target), value - target.rotation);
  if (field === 'x' || field === 'y') {
    return new Map(Array.from(frames, ([index, frame]) =>
      [index, { ...frame, [field]: frame[field] + (value - target[field]) }]));
  }
  if (value <= 0 || !target[field]) return frames;
  if (frames.size === 1) {
    const factor = value / target[field];
    const next = { ...target, width: lock ? target.width * factor : target.width,
      height: lock ? target.height * factor : target.height, [field]: value };
    return new Map([[frames.keys().next().value!, next]]);
  }
  return resizeFrames(frames, target, { x: 1, y: 1, label: t('右下角') },
    field === 'width' ? [value - target.width, 0] : [0, value - target.height], lock);
}

export function flipFrames(frames: Frames, horizontal: boolean): Frames {
  const target = selectionFrame(frames.values());
  if (!target) return frames;
  const next = new Map<number, Frame>();
  const [x, y] = frameCenter(target);
  for (const [index, frame] of frames) {
    const [cx, cy] = frameCenter(frame);
    // Reflect the entire selection, including the angles of rotated children.
    next.set(index, { ...frame, x: frame.x + (horizontal ? 2 * (x - cx) : 0),
      y: frame.y + (horizontal ? 0 : 2 * (y - cy)), rotation: rotationAngle(-frame.rotation),
      flipX: horizontal ? !frame.flipX : frame.flipX, flipY: horizontal ? frame.flipY : !frame.flipY });
  }
  return next;
}

export interface Guides { x?: number; y?: number }

export function snapMove(target: Frame, others: Frame[], page: Pick<Presentation, 'width' | 'height'>,
  offset: Point, tolerance: Point) {
  const bounds = rotatedBounds(target);
  const boxes = others.map(rotatedBounds);
  const guides: Guides = {};
  const result: Point = [...offset];
  for (const i of [0, 1] as const) {
    if (!tolerance[i]) continue;
    const axis = i ? 'y' : 'x', extent = i ? 'height' : 'width';
    const anchors = (box: Box) => [box[axis] + box[extent] / 2, box[axis], box[axis] + box[extent]];
    const moving = anchors(bounds).map(value => value + offset[i]);
    let distance = Infinity;
    const check = (ref: number, current: number) => {
      const diff = ref - current;
      if (Math.abs(diff) <= tolerance[i] && Math.abs(diff) < distance) {
        distance = Math.abs(diff);
        result[i] = offset[i] + diff;
        guides[axis] = ref;
      }
    };
    check(page[extent] / 2, moving[0]);
    check(0, moving[1]);
    check(page[extent], moving[2]);
    for (const box of boxes) {
      const refs = anchors(box);
      check(refs[0], moving[0]);
      for (const ref of [refs[1], refs[2]]) {
        check(ref, moving[1]);
        check(ref, moving[2]);
      }
    }
  }
  return { offset: result, guides };
}
