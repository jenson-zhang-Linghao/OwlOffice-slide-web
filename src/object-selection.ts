import { groupTarget, replaceNested } from './group-target';
import { onLanguageChange, t } from './i18n';
import { dragEndpoint, endpoints, followConnections, hitsConnector, isConnector, ports, withKeys, type Connector } from './connectors';
import { editableObject, type EditableSlide } from './edit-session';
import type { Frame, Point, Presentation, SlideObject } from './model';
import { objectWithFrame, resizeFrames, resizeHandles, rotatePoint, rotatedBounds, selectionFrame,
  type Box, type ResizeHandle } from './object-resize';
import { frameCenter, rotateFrames, rotationAngle, rotationStep, turnBetween } from './object-rotation';

import { snapMove, type Guides } from './object-format';

type Selection = ReadonlySet<number>;

interface Surface {
  canvas: HTMLCanvasElement;
  workspace: HTMLElement;
  outlines: HTMLElement;
  marquee: HTMLElement;
  handles: HTMLElement;
  rotationHandle: HTMLButtonElement;
  angleLabel: HTMLElement;
  guideX: HTMLElement;
  guideY: HTMLElement;
  snap: HTMLInputElement;
  lockRatio: HTMLInputElement;
}

interface SelectionHost {
  slide: () => EditableSlide | undefined;
  size: () => Pick<Presentation, 'width' | 'height'> | undefined;
  changed: () => void;
  repaint: () => void;
  move: (indices: Selection, offset: Point) => void;
  transform: (frames: ReadonlyMap<number, Frame>) => void;
  edit: (index: number, point?: Point) => void;
  commitObjects: (objects: SlideObject[]) => void;
}

interface SelectionTransform {
  target: Frame;
  initial: ReadonlyMap<number, Frame>;
  frames?: ReadonlyMap<number, Frame>;
}

interface PointerDrag {
  pointer: number;
  capture: HTMLElement;
  start: Point;
  client: Point;
  before: Selection;
  moved: boolean;
}

type Gesture = PointerDrag & (
  | { mode: 'move'; hit?: number; offset: Point; guides?: Guides }
  | { mode: 'endpoint'; index: number; end: 0 | 1; line: Connector; preview: Connector; objects: SlideObject[] }
  | { mode: 'marquee'; extend: boolean; box?: Box }
  | (SelectionTransform & { mode: 'resize'; handle: ResizeHandle })
  | (SelectionTransform & { mode: 'rotate'; pivot: Point; previousAngle: number; total: number; angle: number })
);

export function selectionModifier(event: MouseEvent) {
  return event.shiftKey || event.metaKey || event.ctrlKey;
}

export function selectableIndices(slide: EditableSlide) {
  return slide.objects.flatMap((object, index) => editableObject(slide, object) ? [index] : []);
}

export function displaceObject(object: SlideObject, [x, y]: Point): SlideObject {
  return { ...object, frame: { ...object.frame, x: object.frame.x + x, y: object.frame.y + y } };
}

function boxBetween([x1, y1]: Point, [x2, y2]: Point): Box {
  return { x: Math.min(x1, x2), y: Math.min(y1, y2), width: Math.abs(x2 - x1), height: Math.abs(y2 - y1) };
}

function enclosed(frame: Frame, box: Box) {
  const bounds = rotatedBounds(frame);
  return bounds.x >= box.x && bounds.x + bounds.width <= box.x + box.width &&
    bounds.y >= box.y && bounds.y + bounds.height <= box.y + box.height;
}

function hits(frame: Frame, [x, y]: Point, tolerance: Point) {
  const dx = x - frame.x - frame.width / 2;
  const dy = y - frame.y - frame.height / 2;
  const cos = Math.cos(frame.rotation);
  const sin = Math.sin(frame.rotation);
  return Math.abs(dx * cos + dy * sin) <= frame.width / 2 + tolerance[0] &&
    Math.abs(dy * cos - dx * sin) <= frame.height / 2 + tolerance[1];
}

export class ObjectSelector {
  private selection: Selection = new Set();
  private gesture?: Gesture;
  private readonly ends: HTMLButtonElement[] = [];
  private readonly sites = document.createElement('div');
  private readonly resizeButtons: HTMLButtonElement[] = [];

  constructor(private readonly surface: Surface, private readonly host: SelectionHost) {
    const { canvas, workspace, handles, rotationHandle } = surface;
    this.sites.className = 'connection-sites';
    canvas.parentElement!.append(this.sites);
    for (const end of [0, 1]) {
      const button = document.createElement('button');
      button.type = 'button';
      button.dataset.endpoint = String(end);
      button.className = 'connector-end';
      onLanguageChange(() => { button.title = (end ? t('终点') : t('起点')) + t(' · 拖动吸附，按 Alt 自由移动'); });
      button.hidden = true;
      this.ends.push(button);
      canvas.parentElement!.append(button);
    }
    for (const [index, handle] of resizeHandles.entries()) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'resize-handle';
      button.dataset.resizeHandle = String(index);
      button.style.left = `${(handle.x + 1) * 50}%`;
      button.style.top = `${(handle.y + 1) * 50}%`;
      onLanguageChange(() => { button.setAttribute('aria-label', t("{0}缩放锚点", handle.label)); });
      button.addEventListener('keydown', (event) => this.resizeKey(event, handle));
      handles.append(button);
      this.resizeButtons.push(button);
    }
    rotationHandle.addEventListener('keydown', (event) => this.rotationKey(event));
    workspace.addEventListener('pointerdown', (event) => this.pointerDown(event));
    workspace.addEventListener('pointermove', (event) => this.pointerMove(event));
    workspace.addEventListener('pointerup', (event) => this.pointerUp(event));
    for (const type of ['pointercancel', 'lostpointercapture'] as const) {
      workspace.addEventListener(type, (event) => {
        if (event.pointerId === this.gesture?.pointer) this.cancelGesture();
      });
    }
    canvas.addEventListener('dblclick', (event) => {
      const point = this.point(event);
      if (!point || selectionModifier(event) ||
        document.elementFromPoint(event.clientX, event.clientY)?.closest('.resize-handle, .rotation-handle, .move-edge')) return;
      const hit = this.objectAt(point);
      if (hit < 0) return;
      if (!this.selectChild(hit, [], point)) this.select(hit);
      this.host.edit(hit, point);
    });
    window.addEventListener('blur', () => this.cancelGesture());
  }

  private child?: { index: number; path: number[] };
  private readonly empty = new Set<number>();

  // Commands that only work on top-level objects must never target the parent by accident.
  get indices() { return this.child ? this.empty : this.selection; }
  get member() { return this.child; }

  private get target() {
    if (!this.child) return;
    const root = this.host.slide()?.objects[this.child.index];
    if (root) return groupTarget(root, this.child.path);
  }

  selectChild(index: number, path: number[], point?: Point) {
    const slide = this.host.slide();
    const root = slide?.objects[index];
    if (!slide || !root || !editableObject(slide, root)) return false;
    const target = groupTarget(root, path, point);
    if (!target) return false;
    this.cancelGesture();
    this.update(new Set([index]), { index, path: target.path });
    return true;
  }

  private local(point: Point): Point {
    const target = this.target;
    if (!target) return point;
    const p = target.matrix.inverse().transformPoint({ x: point[0], y: point[1] });
    return [p.x, p.y];
  }

  private changeChild(objects: SlideObject[], frame: Frame) {
    const target = this.target;
    if (!target || !this.child) return objects;
    const next = objectWithFrame(target.object, frame);
    if (next === target.object) return objects;
    const updated = objects.slice();
    updated[this.child.index] = replaceNested(target.root, target.path, next);
    return updated;
  }

  private transform(frames: ReadonlyMap<number, Frame>) {
    if (!this.child) return this.host.transform(frames);
    const frame = frames.get(this.child.index);
    const objects = this.host.slide()?.objects;
    if (!objects || !frame) return;
    const updated = this.changeChild(objects, frame);
    if (updated !== objects) this.host.commitObjects(updated);
  }

  nudge(offset: Point) {
    if (!this.child) return this.host.move(this.selection, offset);
    const [x, y] = this.local([0, 0]);
    const [u, v] = this.local(offset);
    this.move([u - x, v - y]);
  }

  private move(offset: Point) {
    if (!this.child) return this.host.move(this.selection, offset);
    const target = this.target;
    if (target) this.transform(new Map([[this.child.index, displaceObject(target.object, offset).frame]]));
  }
  get single() { return !this.child && this.selection.size === 1 ? this.selection.values().next().value : undefined; }

  contextTarget(event: MouseEvent) {
    const point = this.point(event);
    const handles = event.target instanceof Element && this.surface.handles.contains(event.target);
    return { point, index: handles ? this.selection.values().next().value ?? -1 : point ? this.objectAt(point) : -1 };
  }

  select(index: number, extend = false) {
    const slide = this.host.slide();
    const object = slide?.objects[index];
    if (!slide || !object || !editableObject(slide, object)) return;
    this.cancelGesture();
    if (!extend) {
      this.update(new Set([index]));
      return;
    }
    const selection = new Set(this.selection);
    if (selection.has(index)) selection.delete(index);
    else selection.add(index);
    this.update(selection);
  }

  selectIndices(indices: ReadonlySet<number>) {
    const slide = this.host.slide();
    if (!slide) return;
    this.cancelGesture();
    this.update(new Set(Array.from(indices).filter((index) => {
      const object = slide.objects[index];
      return object && editableObject(slide, object);
    })));
  }

  selectAll() {
    const slide = this.host.slide();
    if (!slide) return;
    this.cancelGesture();
    this.update(new Set(selectableIndices(slide)));
  }

  rotate(angle: number) {
    this.cancelGesture();
    const selection = this.selectionTransform();
    if (selection) this.transform(rotateFrames(selection.initial, frameCenter(selection.target), angle));
  }

  clear() {
    this.finishGesture();
    this.update(new Set());
  }

  cancelGesture() {
    if (!this.gesture) return false;
    const { before } = this.gesture;
    this.finishGesture();
    this.update(before, this.child);
    return true;
  }

  preview(objects: SlideObject[]) {
    return followConnections(objects, this.previewGesture(objects));
  }

  private previewGesture(objects: SlideObject[]) {
    const gesture = this.gesture;
    if (gesture?.mode === 'endpoint') return objects.map((o, index) => index === gesture.index ? gesture.preview : o);
    const transformed = gesture?.mode === 'resize' || gesture?.mode === 'rotate' ? gesture.frames : undefined;
    if (this.child) {
      const frame = transformed?.get(this.child.index);
      if (frame) return this.changeChild(objects, frame);
      const target = this.target;
      return target && gesture?.mode === 'move' && gesture.moved
        ? this.changeChild(objects, displaceObject(target.object, gesture.offset).frame) : objects;
    }
    if (transformed) return objects.map((object, index) => {
      const frame = transformed.get(index);
      return frame ? objectWithFrame(object, frame) : object;
    });
    return gesture?.mode === 'move' && gesture.moved
      ? objects.map((object, index) => this.selection.has(index) ? displaceObject(object, gesture.offset) : object)
      : objects;
  }

  draw() {
    const slide = this.host.slide();
    const size = this.host.size();
    const { canvas, outlines, marquee } = this.surface;
    const scaleX = size ? canvas.clientWidth / size.width : 0;
    const scaleY = size ? canvas.clientHeight / size.height : 0;
    const gesture = this.gesture;
    const guides = gesture?.mode === 'move' ? gesture.guides : undefined;
    const { guideX, guideY } = this.surface;
    guideX.hidden = guides?.x === undefined;
    guideY.hidden = guides?.y === undefined;
    if (guides?.x !== undefined) guideX.style.left = guides.x * scaleX + 'px';
    if (guides?.y !== undefined) guideY.style.top = guides.y * scaleY + 'px';
    const offset = gesture?.mode === 'move' && gesture.moved ? gesture.offset : undefined;
    const transformed = gesture?.mode === 'resize' || gesture?.mode === 'rotate' ? gesture.frames : undefined;
    const selected = this.single === undefined ? undefined : slide?.objects[this.single];
    const line = gesture?.mode === 'endpoint' ? gesture.preview : isConnector(selected) ? selected : undefined;
    const points = line && endpoints(line);
    for (const [i, button] of this.ends.entries()) {
      button.hidden = !points;
      if (!points) continue;
      button.style.left = (points[i][0] + (offset?.[0] ?? 0)) * scaleX + 'px';
      button.style.top = (points[i][1] + (offset?.[1] ?? 0)) * scaleY + 'px';
      button.classList.toggle('attached', Boolean(i ? line?.connector.end : line?.connector.start));
    }
    if (gesture?.mode !== 'endpoint') this.sites.replaceChildren();
    const frames: Frame[] = [];
    let position = 0;
    if (!line && slide && scaleX && scaleY) {
      for (const index of this.selection) {
        const frame = transformed?.get(index) ?? (this.child ? this.target?.object.frame : slide.objects[index]?.frame);
        if (!frame) continue;
        frames.push(frame);
        let item = outlines.children[position] as HTMLElement | undefined;
        if (!item) {
          item = document.createElement('div');
          item.className = 'object-selection';
          outlines.append(item);
        }
        item.style.left = `${(frame.x + (offset?.[0] ?? 0)) * scaleX}px`;
        item.style.top = `${(frame.y + (offset?.[1] ?? 0)) * scaleY}px`;
        item.style.width = `${Math.max(2, frame.width * scaleX)}px`;
        item.style.height = `${Math.max(2, frame.height * scaleY)}px`;
        this.position(item, frame, offset ?? [0, 0], scaleX, scaleY);
        position++;
      }
    }
    while (outlines.children.length > position) outlines.lastElementChild!.remove();
    const rotating = gesture?.mode === 'rotate' && gesture.moved;
    const target = rotating && frames.length
      ? { ...gesture.target, rotation: gesture.target.rotation + gesture.angle }
      : selectionFrame(frames);
    this.drawHandles(target, frames.length > 1, offset ?? [0, 0], scaleX, scaleY, rotating);
    const box = slide && gesture?.mode === 'marquee' && gesture.box;
    marquee.hidden = !box;
    if (box) {
      marquee.style.left = `${box.x * scaleX}px`;
      marquee.style.top = `${box.y * scaleY}px`;
      marquee.style.width = `${box.width * scaleX}px`;
      marquee.style.height = `${box.height * scaleY}px`;
    }
  }

  private position(element: HTMLElement, frame: Frame, [dx, dy]: Point, sx: number, sy: number) {
    const target = this.target;
    if (!target) {
      element.style.transform = `rotate(${frame.rotation}rad)`;
      return;
    }
    // Normalize the two axes separately so even a stretched group keeps usable handles.
    const world = new DOMMatrix().scale(sx, sy).multiply(target.matrix)
      .translate(frame.x + dx + frame.width / 2, frame.y + dy + frame.height / 2)
      .rotate(frame.rotation * 180 / Math.PI);
    const { a, b, c, d, e, f } = world;
    const u = Math.hypot(a, b), v = Math.hypot(c, d);
    const min = element === this.surface.handles ? 18 : 2;
    const w = Math.max(min, frame.width * u), h = Math.max(min, frame.height * v);
    Object.assign(element.style, {
      left: e - w / 2 + 'px', top: f - h / 2 + 'px', width: w + 'px', height: h + 'px',
      transform: `matrix(${a/u},${b/u},${c/v},${d/v},0,0)`,
    });
  }

  private drawHandles(frame: Frame | undefined, multiple: boolean, [x, y]: Point, scaleX: number, scaleY: number, rotating: boolean) {
    const { handles, angleLabel } = this.surface;
    handles.hidden = !frame;
    angleLabel.hidden = !frame || !rotating;
    if (!frame) return;
    const naturalWidth = frame.width * scaleX;
    const naturalHeight = frame.height * scaleY;
    const width = Math.max(18, naturalWidth);
    const height = Math.max(18, naturalHeight);
    handles.style.left = `${(frame.x + x) * scaleX + (naturalWidth - width) / 2}px`;
    handles.style.top = `${(frame.y + y) * scaleY + (naturalHeight - height) / 2}px`;
    handles.style.width = `${width}px`;
    handles.style.height = `${height}px`;
    this.position(handles, frame, [x, y], scaleX, scaleY);
    handles.toggleAttribute('data-multiple', multiple);
    if (rotating) {
      const degrees = Math.round(rotationAngle(frame.rotation) * 1800 / Math.PI) / 10 % 360;
      angleLabel.textContent = `${degrees}°`;
      angleLabel.style.transform = `rotate(${-frame.rotation}rad)`;
    }
    const cursors = ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'];
    for (const [index, handle] of resizeHandles.entries()) {
      const direction = Math.round((Math.atan2(handle.y, handle.x) + frame.rotation) * 4 / Math.PI);
      this.resizeButtons[index].style.cursor = cursors[((direction % 4) + 4) % 4];
    }
  }

  private selectionTransform(): SelectionTransform | undefined {
    const slide = this.host.slide();
    const initial = new Map<number, Frame>();
    for (const index of this.selection) {
      const frame = this.child ? this.target?.object.frame : slide?.objects[index]?.frame;
      if (frame) initial.set(index, frame);
    }
    const target = selectionFrame(initial.values());
    return target && { initial, target };
  }

  private resizeKey(event: KeyboardEvent, handle: ResizeHandle) {
    if (event.altKey || event.ctrlKey || event.metaKey) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      this.surface.canvas.focus({ preventScroll: true });
      if (!this.cancelGesture()) this.clear();
      return;
    }
    const step = event.shiftKey ? 10 : 1;
    const offsets: Record<string, Point> = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] };
    if (!Object.hasOwn(offsets, event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    this.cancelGesture();
    const resize = this.selectionTransform();
    if (!resize) return;
    const offset = rotatePoint(offsets[event.key], resize.target.rotation);
    this.transform(resizeFrames(resize.initial, resize.target, handle, offset, event.shiftKey || this.surface.lockRatio.checked));
  }

  private rotationKey(event: KeyboardEvent) {
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      this.surface.canvas.focus({ preventScroll: true });
      if (!this.cancelGesture()) this.clear();
      return;
    }
    if (event.altKey || event.ctrlKey || event.metaKey || !['ArrowLeft', 'ArrowRight'].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    const step = event.shiftKey ? rotationStep : Math.PI / 180;
    this.rotate(event.key === 'ArrowLeft' ? -step : step);
  }

  private update(selection: Selection, child?: { index: number; path: number[] }) {
    const changed = child !== this.child || selection.size !== this.selection.size || Array.from(selection).some((index) => !this.selection.has(index));
    this.child = child;
    this.selection = selection;
    this.draw();
    if (changed) this.host.changed();
  }

  private point(event: MouseEvent): Point | undefined {
    const size = this.host.size();
    const rect = this.surface.canvas.getBoundingClientRect();
    if (!size || !rect.width || !rect.height) return;
    return [(event.clientX - rect.left) * size.width / rect.width, (event.clientY - rect.top) * size.height / rect.height];
  }

  private objectAt(point: Point) {
    const slide = this.host.slide();
    const size = this.host.size();
    const { clientWidth, clientHeight } = this.surface.canvas;
    if (!slide || !size || !clientWidth || !clientHeight) return -1;
    const tolerance: Point = [4 * size.width / clientWidth, 4 * size.height / clientHeight];
    for (let index = slide.objects.length - 1; index >= 0; index--) {
      const object = slide.objects[index];
      if (!editableObject(slide, object)) continue;
      if (isConnector(object) ? hitsConnector(object, point, Math.max(...tolerance)) : hits(object.frame, point, tolerance)) return index;
      if (object.kind === 'group' && groupTarget(object, [], point)) return index;
    }
    return -1;
  }

  private pointerDown(event: PointerEvent) {
    if (!this.host.slide() || this.gesture || !event.isPrimary || event.button !== 0) return;
    const start = this.point(event);
    if (!start) return;
    const { canvas } = this.surface;
    const control = event.target instanceof Element
      ? event.target.closest<HTMLElement>('.resize-handle, .rotation-handle, .move-edge, .connector-end') : null;
    const before = this.selection;
    const drag: PointerDrag = { pointer: event.pointerId, capture: control ?? canvas, start, client: [event.clientX, event.clientY],
      before, moved: false };
    if (control) {
      const selection = this.selectionTransform();
      if (!selection) return;
      drag.start = this.local(start);
      if (control.dataset.endpoint !== undefined) {
        const objects = withKeys(this.host.slide()!.objects);
        const index = this.single!;
        const line = objects[index];
        if (!isConnector(line)) return;
        this.gesture = { ...drag, mode: 'endpoint', line, preview: line, index, objects, end: control.dataset.endpoint === '0' ? 0 : 1 };
        const size = this.host.size()!;
        for (const object of objects) for (const { point } of ports(object)) {
          const dot = document.createElement('i');
          dot.style.left = point[0] / size.width * 100 + '%';
          dot.style.top = point[1] / size.height * 100 + '%';
          this.sites.append(dot);
        }
      } else if (control === this.surface.rotationHandle) {
        const pivot = frameCenter(selection.target);
        this.gesture = { ...drag, ...selection, mode: 'rotate', pivot, total: 0, angle: 0,
          previousAngle: Math.atan2(drag.start[1] - pivot[1], drag.start[0] - pivot[0]) };
      } else if (control.dataset.resizeHandle !== undefined) {
        this.gesture = { ...drag, ...selection, mode: 'resize', handle: resizeHandles[Number(control.dataset.resizeHandle)] };
      } else this.gesture = { ...drag, mode: 'move', offset: [0, 0] };
      event.preventDefault();
      canvas.focus({ preventScroll: true });
      control.setPointerCapture(event.pointerId);
      return;
    }
    const hit = event.target === canvas ? this.objectAt(start) : -1;
    const extend = selectionModifier(event);
    canvas.focus({ preventScroll: true });
    if (hit >= 0 && extend) {
      this.select(hit, true);
      if (event.ctrlKey) event.preventDefault();
      return;
    }
    if (hit >= 0 && this.child && before.has(hit) && this.selectChild(hit, [], start)) {
      drag.start = this.local(start);
      this.gesture = { ...drag, mode: 'move', offset: [0, 0] };
      canvas.setPointerCapture(event.pointerId);
      return;
    }
    if (this.child) this.update(new Set());
    this.gesture = hit >= 0 ? { ...drag, mode: 'move', hit, offset: [0, 0] } : { ...drag, mode: 'marquee', extend };
    canvas.setPointerCapture(event.pointerId);
    if (hit >= 0 && !this.selection.has(hit)) this.update(new Set([hit]));
    else if (hit < 0 && !extend) this.update(new Set());
  }

  private pointerMove(event: PointerEvent) {
    const gesture = this.gesture;
    if (!gesture || event.pointerId !== gesture.pointer || !this.host.slide()) return;
    const [x, y] = gesture.client;
    if (!gesture.moved && Math.hypot(event.clientX - x, event.clientY - y) < 4) return;
    const point = this.point(event);
    if (!point) return;
    gesture.moved = true;
    this.updateGesture(gesture, point, event.shiftKey, event.altKey);
  }

  private updateGesture(gesture: Gesture, point: Point, constrained: boolean, bypass: boolean) {
    if (gesture.mode === 'endpoint') {
      const size = this.host.size()!;
      const tolerance = bypass ? 0 : 12 * size.width / this.surface.canvas.clientWidth;
      if (constrained) {
        const [x, y] = endpoints(gesture.line)[1 - gesture.end];
        point = Math.abs(point[0] - x) > Math.abs(point[1] - y) ? [point[0], y] : [x, point[1]];
      }
      gesture.preview = dragEndpoint(gesture.line, gesture.end, point, gesture.objects, tolerance);
      this.host.repaint();
      return;
    }
    if (this.child) point = this.local(point);
    if (gesture.mode === 'rotate') {
      const [x, y] = gesture.pivot;
      const [dx, dy] = [point[0] - x, point[1] - y];
      const size = this.host.size();
      if (size && Math.hypot(dx, dy) < 4 * size.width / this.surface.canvas.clientWidth) return;
      const angle = Math.atan2(dy, dx);
      gesture.total += turnBetween(gesture.previousAngle, angle);
      gesture.previousAngle = angle;
      const absolute = gesture.target.rotation + gesture.total;
      gesture.angle = constrained ? Math.round(absolute / rotationStep) * rotationStep - gesture.target.rotation : gesture.total;
      gesture.frames = rotateFrames(gesture.initial, gesture.pivot, gesture.angle);
      this.host.repaint();
      return;
    }
    const offset: Point = [point[0] - gesture.start[0], point[1] - gesture.start[1]];
    if (gesture.mode === 'resize') {
      gesture.frames = resizeFrames(gesture.initial, gesture.target, gesture.handle, offset, constrained || this.surface.lockRatio.checked);
      this.host.repaint();
      return;
    }
    if (gesture.mode === 'move') {
      const [x, y] = offset;
      gesture.offset = constrained ? Math.abs(x) >= Math.abs(y) ? [x, 0] : [0, y] : offset;
      const slide = this.host.slide(), size = this.host.size();
      gesture.guides = undefined;
      if (!this.child && slide && size && !bypass && this.surface.snap.checked) {
        const target = this.selectionTransform()?.target;
        if (target) {
          const others = slide.objects.flatMap((object, index) => object.hidden || this.selection.has(index) ? [] : [object.frame]);
          const { clientWidth, clientHeight } = this.surface.canvas;
          const tolerance: Point = [constrained && Math.abs(x) < Math.abs(y) ? 0 : 5 * size.width / clientWidth,
            constrained && Math.abs(x) >= Math.abs(y) ? 0 : 5 * size.height / clientHeight];
          const snapped = snapMove(target, others, size, gesture.offset, tolerance);
          gesture.offset = snapped.offset;
          gesture.guides = snapped.guides;
        }
      }
      this.surface.canvas.parentElement?.setAttribute('data-moving', '');
      this.host.repaint();
      return;
    }
    const slide = this.host.slide();
    if (!slide) return;
    const box = boxBetween(gesture.start, point);
    gesture.box = box;
    const indices = new Set(gesture.extend ? gesture.before : []);
    for (const index of selectableIndices(slide)) {
      if (enclosed(slide.objects[index].frame, box)) indices.add(index);
    }
    this.update(indices);
  }

  private pointerUp(event: PointerEvent) {
    const gesture = this.gesture;
    if (!gesture || event.pointerId !== gesture.pointer) return;
    if (!this.host.slide()) {
      this.cancelGesture();
      return;
    }
    const point = this.point(event);
    const [x, y] = gesture.client;
    if (point && (gesture.moved || Math.hypot(event.clientX - x, event.clientY - y) >= 4)) {
      gesture.moved = true;
      this.updateGesture(gesture, point, event.shiftKey, event.altKey);
    }
    this.finishGesture();
    if (gesture.mode === 'endpoint') {
      if (gesture.line !== gesture.preview) {
        gesture.objects[gesture.index] = gesture.preview;
        this.host.commitObjects(gesture.objects);
      }
    } else if (gesture.mode === 'resize' || gesture.mode === 'rotate') {
      if (gesture.frames) this.transform(gesture.frames);
    } else if (gesture.mode === 'move') {
      if (gesture.moved) this.move(gesture.offset);
      else if (gesture.hit !== undefined) {
        const { hit, before, start } = gesture;
        if (before.size !== 1 || !before.has(hit) || !this.selectChild(hit, [], start)) this.update(new Set([hit]));
      }
    }
  }

  private finishGesture() {
    const gesture = this.gesture;
    if (!gesture) return;
    this.gesture = undefined;
    const { canvas } = this.surface;
    if (gesture.capture.hasPointerCapture(gesture.pointer)) gesture.capture.releasePointerCapture(gesture.pointer);
    canvas.parentElement?.removeAttribute('data-moving');
    this.draw();
    if (gesture.moved && gesture.mode !== 'marquee') this.host.repaint();
  }
}
