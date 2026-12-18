import type { Frame, Point, SlideObject } from './model';

export interface GroupTarget {
  root: SlideObject;
  path: number[];
  matrix: DOMMatrix;
  object: SlideObject;
}

export function frameMatrix(frame: Frame) {
  const { x, y, width, height, rotation, flipX, flipY } = frame;
  return new DOMMatrix().translate(x + width / 2, y + height / 2).rotate(rotation * 180 / Math.PI)
    .scale(flipX ? -1 : 1, flipY ? -1 : 1).translate(-width / 2, -height / 2);
}

// Keep group coordinates intact. The same matrix drives caret painting and picking.
export function groupTarget(root: SlideObject, path: number[], point?: Point, textOnly = false) {
  const visit = (node: SlideObject, matrix: DOMMatrix, indices: number[]): GroupTarget | undefined => {
    if (node.hidden || node.locked || node.origin?.readOnly) return;
    const world = matrix.multiply(frameMatrix(node.frame));
    if (point && node.kind !== 'group') {
      const p = world.inverse().transformPoint({ x: point[0], y: point[1] });
      if (!(p.x >= 0 && p.y >= 0 && p.x <= node.frame.width && p.y <= node.frame.height)) return;
    }
    if (node.kind === 'group' && !node.diagramPart) {
      const box = node.childFrame;
      if (!box.width || !box.height || !node.frame.width || !node.frame.height) return;
      const children = world.scale(node.frame.width / box.width, node.frame.height / box.height).translate(-box.x, -box.y);
      for (let i = node.children.length - 1; i >= 0; i--) {
        if (!point && path[indices.length] !== i) continue;
        const found = visit(node.children[i], children, [...indices, i]);
        if (found) return found;
      }
    } else if (node.kind !== 'group' && (!textOnly || (node.kind === 'shape' && node.editableText)) && indices.length && (point || indices.length === path.length)) {
      return { root, matrix, path: indices, object: node };
    }
  };
  return visit(root, new DOMMatrix(), []);
}

export function nestedShape(root: SlideObject, path: number[]) {
  let node = root;
  for (const i of path) {
    if (node.kind !== 'group' || !node.children[i]) return;
    node = node.children[i];
  }
  if (node.kind === 'shape') return node;
}

export function replaceNested(root: SlideObject, path: number[], shape: SlideObject): SlideObject {
  if (!path.length) return shape;
  if (root.kind !== 'group' || !root.children[path[0]]) return root;
  const children = root.children.slice();
  children[path[0]] = replaceNested(children[path[0]], path.slice(1), shape);
  return { ...root, children };
}
