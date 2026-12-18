import { t } from './i18n';
import { editableObject, manageableObject, type EditableSlide } from './edit-session';
import type { Frame, Group, Point, SlideObject } from './model';
import { objectWithFrame, rotatePoint, selectionFrame } from './object-resize';
import { frameCenter, rotationAngle } from './object-rotation';

export type LayerMove = 'forward' | 'front' | 'backward' | 'back';

interface Arrangement {
  objects: SlideObject[];
  selection: Set<number>;
}

function selectedObjects(slide: EditableSlide, indices: ReadonlySet<number>) {
  return slide.objects.filter((object, index) => indices.has(index) && editableObject(slide, object));
}

function arrangement(objects: SlideObject[], selected: Iterable<SlideObject>): Arrangement {
  const members = new Set(selected);
  return { objects, selection: new Set(objects.flatMap((object, index) => members.has(object) ? [index] : [])) };
}

interface Layer {
  objects: SlideObject[];
  selected: boolean;
}

function layersOf(slide: EditableSlide, indices: ReadonlySet<number>) {
  const layers: Layer[] = [];
  const decorations: SlideObject[] = [];
  for (const [index, object] of slide.objects.entries()) {
    const editable = editableObject(slide, object);
    if (!manageableObject(slide, object) && !object.origin) {
      decorations.push(object);
      continue;
    }
    const previous = layers.at(-1);
    if (previous && object.origin?.readOnly && previous.objects[0].origin?.path === object.origin.path) previous.objects.push(object);
    else layers.push({ objects: [object], selected: editable && indices.has(index) });
  }
  return { decorations, layers };
}

export function availableLayerMoves(slide: EditableSlide, indices: ReadonlySet<number>) {
  const { layers } = layersOf(slide, indices);
  return {
    forward: layers.some((item, index) => item.selected && layers[index + 1]?.selected === false),
    backward: layers.some((item, index) => item.selected && layers[index - 1]?.selected === false),
  };
}

export function moveLayers(slide: EditableSlide, indices: ReadonlySet<number>, action: LayerMove): Arrangement | undefined {
  const { decorations, layers } = layersOf(slide, indices);
  const selected = layers.filter((item) => item.selected);
  if (!selected.length) return;
  let ordered = layers;
  if (action === 'front' || action === 'back') {
    const others = layers.filter((item) => !item.selected);
    ordered = action === 'front' ? [...others, ...selected] : [...selected, ...others];
  } else {
    ordered = layers.slice();
    const forward = action === 'forward';
    const step = forward ? 1 : -1;
    for (let index = forward ? ordered.length - 2 : 1; forward ? index >= 0 : index < ordered.length; index -= step) {
      const neighbor = index + step;
      if (ordered[index].selected && !ordered[neighbor].selected) {
        [ordered[index], ordered[neighbor]] = [ordered[neighbor], ordered[index]];
      }
    }
  }
  if (ordered.every((item, index) => item === layers[index])) return;
  return arrangement([...decorations, ...ordered.flatMap((item) => item.objects)], selected.flatMap((item) => item.objects));
}

// The pane lists foreground first. The document stores background first.
export function dropLayers(slide: EditableSlide, indices: ReadonlySet<number>, target: number, above: boolean) {
  const anchor = slide.objects[target];
  const moving = selectedObjects(slide, indices);
  if (!anchor || !moving.length || moving.includes(anchor)) return;
  const members = new Set(moving);
  const objects = slide.objects.filter(o => !members.has(o));
  objects.splice(objects.indexOf(anchor) + Number(above), 0, ...moving);
  if (objects.some((o, i) => o !== slide.objects[i])) return arrangement(objects, moving);
}

export function canGroup(slide: EditableSlide, indices: ReadonlySet<number>) {
  const selected = selectedObjects(slide, indices);
  return selected.length > 1 && selected.every((object) => !object.placeholder && !object.origin?.noGroup);
}

export function groupObjects(slide: EditableSlide, indices: ReadonlySet<number>): Arrangement | undefined {
  if (!canGroup(slide, indices)) return;
  const children = selectedObjects(slide, indices);
  const bounds = selectionFrame(children.map((object) => object.frame))!;
  const frame = { ...bounds, width: Math.max(1, bounds.width), height: Math.max(1, bounds.height) };
  const { x, y, width, height } = frame;
  const names = new Set(slide.objects.map((object) => object.name));
  let id = 1;
  while (names.has(t("组合 {0}", id))) id++;
  const group: SlideObject & Group = { kind: 'group', name: t("组合 {0}", id), frame, children,
    childFrame: { x, y, width, height }, ungroupable: true };
  const members = new Set(children);
  const top = children.at(-1);
  const objects = slide.objects.flatMap((object) => object === top ? [group] : members.has(object) ? [] : [object]);
  return arrangement(objects, [group]);
}

function childInSlide(group: Group, child: Frame): Frame | undefined {
  const { frame, childFrame } = group;
  const sx = frame.width / childFrame.width;
  const sy = frame.height / childFrame.height;
  if (!(sx > 0 && sy > 0 && Number.isFinite(sx) && Number.isFinite(sy))) return;
  const transform = ([x, y]: Point) => rotatePoint([x * sx * (frame.flipX ? -1 : 1), y * sy * (frame.flipY ? -1 : 1)], frame.rotation);
  const [ux, uy] = transform(rotatePoint([1, 0], child.rotation));
  const [vx, vy] = transform(rotatePoint([0, 1], child.rotation));
  const dx = Math.hypot(ux, uy);
  const dy = Math.hypot(vx, vy);
  // Opposite scale factors can shear a slanted element. An ungrouped DrawingML frame cannot represent shear.
  if (Math.abs(ux * vx + uy * vy) > 1e-8 * dx * dy) return;
  const [cx, cy] = frameCenter(child);
  const [gx, gy] = frameCenter(frame);
  const [mx, my] = transform([cx - childFrame.x - childFrame.width / 2, cy - childFrame.y - childFrame.height / 2]);
  const width = child.width * dx;
  const height = child.height * dy;
  const rotation = rotationAngle(Math.atan2(uy, ux) - (frame.flipX ? Math.PI : 0));
  return { x: gx + mx - width / 2, y: gy + my - height / 2, width, height, rotation,
    flipX: frame.flipX !== child.flipX, flipY: frame.flipY !== child.flipY };
}

function groupFrames(slide: EditableSlide, indices: ReadonlySet<number>) {
  const groups = selectedObjects(slide, indices).filter((object): object is SlideObject & Group => object.kind === 'group' && !object.diagramPart);
  const placements = new Map<SlideObject, Frame[]>();
  if (!groups.length) return;
  for (const group of groups) {
    if (!group.ungroupable || !group.children.length) return;
    const frames = group.children.map((object) => childInSlide(group, object.frame));
    if (frames.some((frame) => !frame)) return;
    placements.set(group, frames as Frame[]);
  }
  return placements;
}

export function canUngroup(slide: EditableSlide, indices: ReadonlySet<number>) {
  return Boolean(groupFrames(slide, indices));
}

export function ungroupObjects(slide: EditableSlide, indices: ReadonlySet<number>): Arrangement | undefined {
  const placements = groupFrames(slide, indices);
  if (!placements) return;
  const selected = new Set<SlideObject>();
  const objects = slide.objects.flatMap((object, index) => {
    const frames = placements.get(object);
    if (frames && object.kind === 'group') {
      const children = object.children.map((child, index) => objectWithFrame(child, frames[index]));
      children.forEach((child) => selected.add(child));
      return children;
    }
    if (indices.has(index)) selected.add(object);
    return [object];
  });
  return arrangement(objects, selected);
}
