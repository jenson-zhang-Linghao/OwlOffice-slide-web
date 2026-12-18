import { binaryView } from './compound-file';
import { concat, longs, raw, replace } from './ppt-binary';
import { drawingRecords, masterShapes } from './ppt-drawing';
import { field, RecordType as R, recordAt, records, type PptRecord } from './ppt-records';
import { tagName } from './ppt-text-tags';

const builds = new Set<number>([R.ParaBuild, R.ChartBuild, R.DiagramBuild]);
const effect = (r: PptRecord) => r.type === R.TimeNode || r.type === R.SubEffect;
type Shapes = ReturnType<typeof masterShapes>;

// MS-PPT HashCode10 uses a fixed pseudo-random table, indexed by shape ID and animation byte.
let random: Uint32Array | undefined;
function animationHash(shapes: Shapes) {
  if (!random) {
    random = new Uint32Array(256 * 256);
    let seed = 1;
    const next = () => (seed = ((seed * 0x343fd + 0x269ec3) >>> 16) & 0x7fff) & 255;
    for (let i = 0; i < random.length; i++) random[i] = next() | next() << 8 | next() << 16 | next() << 24;
  }
  let hash = 0;
  for (const [id, shape] of shapes) {
    const data = shape.children.find(r => r.type === R.ClientData);
    const info = records(data).find(r => r.type === R.AnimationInfo);
    const atom = records(info).find(r => r.type === R.AnimationInfoAtom);
    for (let i = 0; i < 28; i++) hash ^= random[((id * (i + 1) & 255) << 8) + (atom?.bytes[i] ?? 0)];
  }
  return hash >>> 0;
}

// An absent result drops one effect or build, not its siblings. Only descend into timing containers.
function rewriteNode(node: PptRecord, ids: ReadonlyMap<number, number>, removed: Set<number>, targets: number[], depth = 0): Uint8Array | undefined {
  if ((node.type === R.VisualShape && field(node, 4) === 1) || node.type === R.Build) {
    const old = field(node, 8);
    if (old === undefined) return raw(node);
    if (removed.has(old)) return;
    const id = ids.get(old);
    targets.push(id ?? old);
    if (id === undefined) return raw(node);
    const bytes = node.bytes.slice();
    binaryView(bytes).setUint32(8, id, true);
    return replace(node, bytes);
  }
  if ((raw(node)[0] & 15) !== 15 || depth >= 64) return raw(node);
  const parts: Uint8Array[] = [];
  let dropped = false, kept = false;
  for (const child of records(node)) {
    const start = targets.length;
    const rewritten = rewriteNode(child, ids, removed, targets, depth + 1);
    if (!rewritten) {
      targets.length = start;
      // Propagate missing targets up through behavior wrappers to their owning time node.
      if (!effect(child) && !builds.has(child.type)) return;
      // A sub-effect can disappear while the parent's own behavior still has a live target.
      if (child.type !== R.SubEffect) dropped = true;
      continue;
    }
    if (effect(child) || builds.has(child.type)) kept = true;
    parts.push(rewritten);
  }
  if (dropped && !kept && (effect(node) || node.type === R.BuildList)) return;
  return replace(node, concat(parts));
}

export function rebindAnimation(tags: PptRecord, original: PptRecord[], drawing: Uint8Array,
  ids: ReadonlyMap<number, number>, check: { targets?: number[] }) {
  const groups = records(tags);
  const tag = groups.find(item => tagName(item) === '___PPT10');
  if (!tag) return raw(tags);
  const children = records(tag);
  const data = children.find(r => r.type === R.TagData);
  if (!data) return raw(tags);
  const before = masterShapes(drawingRecords(original));
  const after = masterShapes(drawingRecords([recordAt(drawing, 0)]));
  const removed = new Set([...before.keys()].filter(id => !after.has(ids.get(id) ?? id)));
  if (!removed.size && !ids.size && before.size === after.size) return raw(tags);
  const targets = check.targets ??= [];
  const output: Uint8Array[] = [];
  for (const item of records(data)) {
    if (item.type === R.AnimationHash && field(item, 0) && field(item, 0) === animationHash(before)) {
      output.push(replace(item, longs(animationHash(after))));
    } else if (item.type === R.TimeNode || item.type === R.BuildList) {
      const start = targets.length;
      const updated = rewriteNode(item, ids, removed, targets);
      if (updated) output.push(updated);
      else targets.length = start;
    } else output.push(raw(item));
  }
  const updated = replace(tag, concat(children.map(r => r === data ? replace(data, concat(output)) : raw(r))));
  return replace(tags, concat(groups.map(r => r === tag ? updated : raw(r))));
}
