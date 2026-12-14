import type { Frame, Presentation } from './model';
import { rotatedBounds } from './object-resize';

export type Alignment = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom' | 'horizontal' | 'vertical';

export function canAlign(action: Alignment, count: number, toSlide: boolean) {
  const distribute = action === 'horizontal' || action === 'vertical';
  return count >= (distribute ? 2 : 1) + (toSlide ? 0 : 1);
}

export function alignFrames(frames: ReadonlyMap<number, Frame>, slide: Pick<Presentation, 'width' | 'height'>,
  action: Alignment, toSlide: boolean) {
  const result = new Map<number, Frame>();
  if (!canAlign(action, frames.size, toSlide)) return result;
  const horizontal = ['left', 'center', 'right', 'horizontal'].includes(action);
  const axis = horizontal ? 'x' : 'y';
  const extent = horizontal ? 'width' : 'height';
  const items = Array.from(frames, ([index, frame]) => {
    const box = rotatedBounds(frame);
    return { index, frame, start: box[axis], size: box[extent] };
  });
  const move = (item: typeof items[number], delta: number) => {
    if (Math.abs(delta) > 1e-7) result.set(item.index, { ...item.frame, [axis]: item.frame[axis] + delta });
  };
  if (action === 'horizontal' || action === 'vertical') {
    // With a selection, pin the two outer objects. On a slide, include equal outer margins.
    items.sort((a, b) => (a.start + a.size / 2) - (b.start + b.size / 2));
    const last = items.at(-1)!;
    const start = toSlide ? 0 : items[0].start;
    const end = toSlide ? slide[extent] : last.start + last.size;
    const gap = (end - start - items.reduce((total, item) => total + item.size, 0)) / (items.length + (toSlide ? 1 : -1));
    let cursor = toSlide ? gap : start;
    for (const item of items) {
      move(item, cursor - item.start);
      cursor += item.size + gap;
    }
  } else {
    const start = toSlide ? 0 : Math.min(...items.map(item => item.start));
    const end = toSlide ? slide[extent] : Math.max(...items.map(item => item.start + item.size));
    const ratio = action === 'left' || action === 'top' ? 0 : action === 'right' || action === 'bottom' ? 1 : 0.5;
    for (const item of items) move(item, start + (end - start - item.size) * ratio - item.start);
  }
  return result;
}
