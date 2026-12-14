import type { Frame, Point } from './model';
import { rotatePoint } from './object-resize';

export const rotationStep = Math.PI / 12;
const fullTurn = 2 * Math.PI;

export function frameCenter(frame: Frame): Point {
  return [frame.x + frame.width / 2, frame.y + frame.height / 2];
}

export function rotationAngle(angle: number) {
  return ((angle % fullTurn) + fullTurn) % fullTurn;
}

export function turnBetween(from: number, to: number) {
  return rotationAngle(to - from + Math.PI) - Math.PI;
}

export function rotateFrames(frames: ReadonlyMap<number, Frame>, pivot: Point, angle: number): ReadonlyMap<number, Frame> {
  const turn = turnBetween(0, angle);
  if (Math.abs(turn) < 1e-10) return frames;
  const [x, y] = pivot;
  const next = new Map<number, Frame>();
  for (const [index, frame] of frames) {
    const center = frameCenter(frame);
    const [dx, dy] = [center[0] - x, center[1] - y];
    const [rx, ry] = rotatePoint([dx, dy], turn);
    next.set(index, { ...frame, x: frame.x + (rx - dx), y: frame.y + (ry - dy),
      rotation: rotationAngle(frame.rotation + turn) });
  }
  return next;
}
