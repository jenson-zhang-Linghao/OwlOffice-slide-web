import type { Frame, Group, Point, Shape, SlideObject, TextBody } from './model';
import { attr, child, children, isTrue, number } from './ooxml';
import { themeColor, type Theme } from './drawing';
import { readText } from './pptx-text';

interface Item {
  body: TextBody;
  parent?: Item;
  level: number;
  span: number;
  left: number;
  box?: Frame;
}

// Only data nodes own content. Presentation and transition points often repeat it.
function orderedItems(root: Element, theme: Theme) {
  const points = new Map<string, Element>();
  const roots: string[] = [];
  for (const pt of children(child(root, 'ptLst'), 'pt')) {
    const id = attr(pt, 'modelId');
    const type = attr(pt, 'type') ?? 'node';
    if (!id || !['node', 'asst', 'doc'].includes(type)) continue;
    points.set(id, pt);
    if (type === 'doc') roots.push(id);
  }
  const edges = new Map<string, { id: string; order: number }[]>();
  const incoming = new Set<string>();
  for (const cxn of children(child(root, 'cxnLst'), 'cxn')) {
    if ((attr(cxn, 'type') ?? 'parOf') !== 'parOf') continue;
    const src = attr(cxn, 'srcId'), dest = attr(cxn, 'destId');
    if (!src || !dest || !points.has(src) || !points.has(dest)) continue;
    const list = edges.get(src) ?? [];
    list.push({ id: dest, order: number(cxn, 'srcOrd') });
    edges.set(src, list);
    incoming.add(dest);
  }
  for (const list of edges.values()) list.sort((a, b) => a.order - b.order);
  const result: Item[] = [];
  const seen = new Set<string>();
  // Walk disconnected points too. A malformed cycle must not hang the viewer.
  for (const start of [...roots, ...Array.from(points.keys()).filter(id => !incoming.has(id)), ...points.keys()]) {
    if (seen.has(start)) continue;
    const stack: { id: string; parent?: Item }[] = [{ id: start }];
    while (stack.length) {
      const { id, parent } = stack.pop()!;
      if (seen.has(id)) continue;
      seen.add(id);
      const pt = points.get(id)!;
      const tx = child(pt, 't');
      let owner = parent;
      if (tx && attr(pt, 'type') !== 'doc' && !isTrue(attr(child(pt, 'prSet'), 'phldr'))) {
        const body = readText(tx, [], [], theme);
        if (body?.paragraphs.some(p => p.runs.some(run => run.text.trim()))) {
          owner = { body, parent, level: parent ? parent.level + 1 : 0, span: 0, left: 0 };
          result.push(owner);
        }
      }
      const next = edges.get(id) ?? [];
      for (let i = next.length - 1; i >= 0; i--) stack.push({ id: next[i].id, parent: owner });
    }
  }
  return result;
}

function frameAt(x: number, y: number, width: number, height: number): Frame {
  return { x: x - width / 2, y: y - height / 2, width, height, flipX: false, flipY: false, rotation: 0 };
}

function treeLayout(items: Item[], w: number, h: number) {
  let leaves = 0, levels = 0;
  for (let i = items.length - 1; i >= 0; i--) {
    const item = items[i];
    item.span ||= 1;
    if (item.parent) item.parent.span += item.span;
    else leaves += item.span;
    levels = Math.max(levels, item.level + 1);
  }
  const dx = w / leaves, dy = h / levels;
  let cursor = 0;
  for (const item of items) {
    item.left = item.parent?.left ?? cursor;
    if (item.parent) item.parent.left += item.span;
    else cursor += item.span;
    item.box = frameAt((item.left + item.span / 2) * dx, (item.level + 0.5) * dy, dx * 0.9, dy * 0.63);
  }
}

function fitText(body: TextBody, box: Frame): TextBody {
  const pad = Math.min(8, box.width / 12, box.height / 10);
  const w = box.width - 2 * pad, h = box.height - 2 * pad;
  const lengths = body.paragraphs.flatMap(p => p.runs.map(r => r.text).join('').split('\n'))
    .map(s => Array.from(s).reduce((sum, c) => sum + (c.charCodeAt(0) < 128 ? 0.6 : 1), 0));
  let size = Math.min(24, h * 0.66, w);
  while (size > 1 && lengths.reduce((lines, n) => lines + Math.max(1, Math.ceil(n * size / w)), 0) * size * 1.35 > h) size *= 0.9;
  return { paragraphs: body.paragraphs.map(p => ({ ...p, align: 'center', before: 0, after: 0, lineSpacing: undefined,
    indent: 0, firstLineIndent: 0, rightIndent: 0, bullet: undefined,
    runs: p.runs.map(r => ({ text: r.text, style: { ...r.style, size, color: '#17283e' } })) })),
    wrap: true, clip: true, anchor: 'ctr', padding: [pad, pad, pad, pad] };
}

// Only used when no usable cached drawing exists. Keep the native graphicFrame
// and all its diagram parts intact; these generated children are display-only.
export function diagramPreview(root: Element, layout: Element | undefined, part: string, frame: Frame, theme: Theme): Group | undefined {
  const items = orderedItems(root, theme);
  const n = items.length;
  if (!n) return;
  const { width: w, height: h } = frame;
  const categories = children(child(layout, 'catLst'), 'cat').map(cat => attr(cat, 'type'));
  const doc = children(child(root, 'ptLst'), 'pt').find(pt => attr(pt, 'type') === 'doc');
  const kind = [attr(layout, 'uniqueId'), attr(child(doc, 'prSet'), 'loTypeId'), ...categories].join(' ').toLowerCase();
  const cycle = n >= 3 && /cycle|circular/.test(kind);
  const process = /process|chevron|arrow/.test(kind);
  const tree = !cycle && !process && items.some(item => item.parent);
  if (tree) treeLayout(items, w, h);
  else if (cycle) {
    const step = 2 * Math.PI / n;
    const size = Math.min(0.31, 0.75 * Math.sin(step / 2));
    items.forEach((item, i) => {
      item.box = frameAt(w * (0.5 + 0.33 * Math.sin(i * step)), h * (0.5 - 0.35 * Math.cos(i * step)), w * size, h * size * 0.82);
    });
  } else {
    const cols = process ? (w >= h ? n : 1) : Math.min(n, Math.max(1, Math.round(Math.sqrt(n * w / h / 2))));
    const dx = w / cols, dy = h / Math.ceil(n / cols);
    items.forEach((item, i) => {
      item.box = frameAt((i % cols + 0.5) * dx, (Math.floor(i / cols) + 0.5) * dy, dx * (process ? 0.82 : 0.94), dy * 0.78);
    });
  }
  const color = themeColor(theme, 'accent1') ?? '#3668aa';
  const stroke = { color, width: Math.min(2, w / 100, h / 100), cap: 'round' as const, dash: [] };
  const lines: SlideObject[] = [];
  const nodes: Shape[] = [];
  const center = (b: Frame): Point => [b.x + b.width / 2, b.y + b.height / 2];
  for (const [i, item] of items.entries()) {
    const box = item.box!;
    const from = tree ? item.parent : process || cycle ? items[i - 1] ?? (cycle ? items[n - 1] : undefined) : undefined;
    if (from) {
      const a = center(from.box!), b = center(box);
      const mid = (a[1] + b[1]) / 2;
      const points: Point[] = tree ? [a, [a[0], mid], [b[0], mid], b] : [a, b];
      lines.push({ kind: 'shape', geometry: 'line', frame: frameAt(w / 2, h / 2, w, h), stroke,
        paths: [{ fill: false, stroke: true, commands: points.map((point, k) => ({ kind: k ? 'line' : 'move', point })) }] });
    }
    nodes.push({ kind: 'shape', frame: box, geometry: 'roundRect', adjustments: { adj: 8500 },
      fill: { kind: 'solid', color: '#eef4fc' }, stroke, text: fitText(item.body, box) });
  }
  return { kind: 'group', frame, childFrame: frameAt(w / 2, h / 2, w, h), children: [...lines, ...nodes],
    diagramPart: part, diagramFallback: true };
}
