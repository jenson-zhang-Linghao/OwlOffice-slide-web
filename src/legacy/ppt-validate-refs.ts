import type { TableObject } from '../table-edit';
import { binaryView, type CompoundFile } from './compound-file';
import { raw } from './ppt-binary';
import { embeddedObject, externalId } from './ppt-chart';
import type { ChartStore } from './ppt-chart-write';
import { geometry, LegacyImages, type masterShapes } from './ppt-drawing';
import { complexProperties } from './ppt-geometry';
import { stripActions, type LinkChanges } from './ppt-links';
import { field, records, RecordType as R, utf16, type PptRecord } from './ppt-records';
import { TABLE_FLAGS, TABLE_ROWS } from './ppt-table';
import { boundaries } from './ppt-table-write';
import { tagName } from './ppt-text-tags';

const child = (r: PptRecord | undefined, type: number) => records(r).find(item => item.type === type);
const same = (a: Uint8Array, b?: Uint8Array) => a.length === b?.length && a.every((v, i) => v === b[i]);

export function checkLinks(doc: PptRecord, links: LinkChanges) {
  const slides = records(records(doc).find(r => r.type === R.SlideList && r.instance === 0))
    .filter(r => r.type === R.SlidePersist).map(r => field(r, 12));
  const pending = new Map(links.moved);
  for (const entry of records(child(doc, R.ExternalList))) {
    if (entry.type !== R.Hyperlink) continue;
    const key = field(child(entry, R.HyperlinkAtom), 0);
    if (!key || !pending.has(key)) continue;
    const { id, page } = pending.get(key)!;
    const location = records(entry).find(r => r.type === R.CString && r.instance === 3);
    const target = location && utf16.decode(location.bytes).split(',', 2);
    if (!target || +target[0] !== id || +target[1] !== page || slides[page - 1] !== id)
      throw new Error('Wrong PPT hyperlink target');
    pending.delete(key);
  }
  if (pending.size) throw new Error('Missing PPT hyperlink');
  checkDeletedActions(doc, links.deleted);
}

export function checkDeletedActions(parent: PptRecord, deleted: Set<number>) {
  if (deleted.size && stripActions(parent, deleted).length !== parent.bytes.length + 8)
    throw new Error('Dangling PPT action');
}

export function checkAnimation(children: PptRecord[], expected: number[], shapes: ReturnType<typeof masterShapes>,
  remapped: ReadonlySet<number>) {
  let i = 0;
  function visit(node: PptRecord, depth: number) {
    if ((node.type === R.VisualShape && field(node, 4) === 1) || node.type === R.Build) {
      const id = field(node, 8);
      if (id !== undefined && (expected[i++] !== id || (remapped.has(id) && !shapes.has(id))))
        throw new Error('Wrong PPT animation target');
    } else if (depth < 64 && (raw(node)[0] & 15) === 15) {
      for (const part of records(node)) visit(part, depth + 1);
    }
  }
  for (const tags of children.filter(r => r.type === R.ProgTags)) {
    const tag = records(tags).find(r => tagName(r) === '___PPT10');
    for (const node of records(child(tag, R.TagData))) {
      if (node.type === R.TimeNode || node.type === R.BuildList) visit(node, 0);
    }
  }
  if (expected.length !== i) throw new Error('Lost PPT animation');
}

// Check changed references against the actual compound file. Never instantiate an OLE server.
export function chartReferences(doc: PptRecord) {
  const refs = new Map<number, number>();
  for (const entry of records(child(doc, R.ExternalList))) {
    const obj = embeddedObject(entry);
    if (obj) refs.set(obj.id, obj.persist);
  }
  return refs;
}

export function checkChart(children: PptRecord[], id: number, refs: Map<number, number>,
  written: ChartStore['written'] | undefined, lookup: (id: number) => PptRecord | undefined) {
  const expected = written?.get(id);
  if (!expected || externalId(children) !== id || refs.get(id) !== expected.persist)
    throw new Error('Wrong PPT chart reference');
  const storage = lookup(expected.persist);
  if (storage?.type !== R.OleStorage || !storage.bytes.length || !same(expected.storage, raw(storage)))
    throw new Error('Missing or altered PPT chart storage');
}

// Load the Pictures stream only if a modified object actually references a bitmap.
export function imageChecks(atoms: PptRecord[], file: CompoundFile) {
  let images: LegacyImages | undefined;
  const verified = new Set<number>();
  return (index: number, uid?: Uint8Array) => {
    images ??= new LegacyImages(atoms, file.readView('Pictures'));
    const actual = images.imageUid(index);
    if (!actual || actual.length !== 16 || (uid && !same(uid, actual))) throw new Error('PPT image index');
    if (!verified.has(index)) {
      const blip = images.blip(index);
      if (!blip || blip.bytes.length <= 16 || blip.type < 0xf018 || blip.type > 0xf117)
        throw new Error('PPT image record');
      verified.add(index);
    }
    return actual;
  };
}

// Rebuilt tables have integer child anchors in master units. Compare every rectangle
// with the model and reject gaps or overlaps even when the source model itself is invalid.
export function checkTables(nodes: PptRecord[], expected: Map<number, TableObject>) {
  function visit(items: PptRecord[], depth: number) {
    if (depth > 64 || !expected.size) return;
    for (const item of items) {
      if (item.type !== R.ShapeGroup) continue;
      const [head, ...members] = records(item);
      if (head?.type !== R.ShapeContainer) continue;
      const id = field(child(head, R.Shape), 0);
      if (id === undefined) continue;
      const table = expected.get(id);
      if (!table) { visit(members, depth + 1); continue; }
      const props = child(head, R.TertiaryProperties);
      if (!props || field(props, 2) !== 1 ||
        binaryView(props.bytes).getUint16(0, true) !== TABLE_FLAGS) throw new Error('PPT table marker');
      const heights = complexProperties(props).get(TABLE_ROWS);
      const { rows, columns } = table.grid;
      const x = boundaries(columns), y = boundaries(rows);
      if (!heights || heights.length !== 6 + 4 * rows.length) throw new Error('PPT table rows');
      const view = binaryView(heights);
      if (view.getUint16(0, true) !== rows.length || view.getUint16(4, true) !== 4 ||
        rows.some((_, r) => view.getInt32(6 + r * 4, true) !== y[r + 1] - y[r])) throw new Error('PPT row size');
      const occupied = new Uint8Array(rows.length * columns.length);
      let index = 0;
      for (const member of members) {
        if (member.type !== R.ShapeContainer) continue;
        const kind = child(member, R.Shape)?.instance;
        if (kind === undefined || geometry.get(kind) !== 'rect') continue;
        const cell = table.cells[index++], anchor = child(member, R.ChildAnchor);
        if (!cell || anchor?.bytes.length !== 16) throw new Error('PPT cell anchor');
        const { row, column, rowSpan, colSpan } = cell;
        const bounds = [x[column], y[row], x[column + colSpan], y[row + rowSpan]];
        const anchorView = binaryView(anchor.bytes);
        if (!(bounds[2] > bounds[0] && bounds[3] > bounds[1]) ||
          bounds.some((v, i) => anchorView.getInt32(i * 4, true) !== v))
          throw new Error('PPT cell span');
        for (let r = row; r < row + rowSpan; r++) for (let c = column; c < column + colSpan; c++) {
          const slot = r * columns.length + c;
          if (occupied[slot]) throw new Error('PPT overlapping cells');
          occupied[slot] = 1;
        }
      }
      if (index !== table.cells.length || occupied.includes(0)) throw new Error('PPT missing cells');
      expected.delete(id);
    }
  }
  visit(nodes, 0);
  if (expected.size) throw new Error('Missing PPT table');
}
