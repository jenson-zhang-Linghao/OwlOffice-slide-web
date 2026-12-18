import { changedRange, type TextChange, type TextEdit } from '../edit-text';
import { concat, container, longs, raw, replace, utf16le } from './ppt-binary';
import { field, RecordType as R, recordAt, records, utf16, type PptRecord } from './ppt-records';
import { legacyText } from './ppt-text';

function action(record: PptRecord) {
  if (record.type === R.Interactive && (raw(record)[0] & 15) === 15)
    return records(record).find(r => r.type === R.InteractiveAtom);
}

function canCopy(record: PptRecord) {
  const kind = action(record)?.bytes[8];
  return kind === 3 || kind === 4; // Jump or hyperlink. Do not duplicate program or macro actions.
}

export function copyActions(metadata?: PptRecord) {
  const items = records(metadata).filter(canCopy);
  return items.length ? recordAt(container(R.ClientData, items.map(raw)), 0) : undefined;
}

function changes(before: string, after: string, edits: readonly TextEdit[]) {
  const result = edits.filter((e): e is TextChange => 'text' in e);
  let value = before;
  for (const edit of result) {
    if (edit.start < 0 || edit.start > edit.end || edit.end > value.length) return [changedRange(before, after)];
    value = value.slice(0, edit.start) + edit.text + value.slice(edit.end);
  }
  return value === after ? result : [changedRange(before, after)];
}

// PPT offsets count UTF-16 units. Some writers include the implicit final CR in the last link.
function moveRange(range: PptRecord, before: string, after: string, edits: TextChange[]) {
  let start = field(range, 0), end = field(range, 4);
  if (start === undefined || end === undefined || start >= end || end > before.length + 1) return;
  if (!edits.length) return raw(range);
  const trailing = end > before.length;
  end = Math.min(end, before.length);
  for (const edit of edits) {
    const delta = edit.text.length - (edit.end - edit.start);
    if (edit.end <= start) {
      start += delta;
      end += delta;
    } else if (edit.start < end) {
      // Replacing the exact linked phrase keeps its action. Replacing a larger block removes it.
      if (edit.start <= start && edit.end >= end && (edit.start !== start || edit.end !== end)) return;
      if (edit.start < start) start = edit.start + edit.text.length;
      end = edit.end > end ? edit.start : end + delta;
      if (end <= start) return;
    }
  }
  if (end > start && end <= after.length)
    return replace(range, longs(start, end + Number(trailing && end === after.length)));
}

export function textActions(source: PptRecord[], encoded: Uint8Array, edits: readonly TextEdit[] = [], clone = false) {
  if (!source.some(r => r.type === R.TextRange)) return encoded;
  const text = (items: PptRecord[]) => legacyText(items).value.replace(/[\r\v]/g, '\n');
  const before = text(source);
  const after = text(records({ type: R.ClientTextbox, bytes: encoded, instance: 0, end: encoded.length }));
  const history = changes(before, after, edits);
  const output = [encoded];
  source.forEach((item, i) => {
    if (item.type !== R.Interactive || source[i + 1]?.type !== R.TextRange || (clone && !canCopy(item))) return;
    const range = moveRange(source[i + 1], before, after, history);
    if (range) output.push(raw(item), range);
  });
  return concat(output);
}

const parents = new Set<number>([R.Document, R.SlideList, R.Slide, R.Notes, R.MainMaster, R.Drawing,
  R.DrawingContainer, R.ShapeGroup, R.ShapeContainer, R.ClientData, R.ClientTextbox]);

export function stripActions(parent: PptRecord, deleted: Set<number>, depth = 0): Uint8Array {
  if (!parents.has(parent.type) || depth > 80) return raw(parent);
  const children = records(parent);
  const output: Uint8Array[] = [];
  for (let i = 0; i < children.length; i++) {
    const item = children[i];
    const info = action(item);
    const id = field(info, 4);
    if (info?.bytes[8] === 4 && id !== undefined && deleted.has(id)) {
      if (children[i + 1]?.type === R.TextRange) i++;
      continue;
    }
    output.push(stripActions(item, deleted, depth + 1));
  }
  const unchanged = output.length === children.length && output.every((part, i) => part.length === children[i].bytes.length + 8);
  return unchanged ? raw(parent) : replace(parent, concat(output));
}

// ExHyperlink stores both a stable slide ID and a one-based slide number. Only patch local subaddresses.
export interface LinkChanges {
  deleted: Set<number>;
  moved: Map<number, { id: number; page: number }>;
}

export function updateSlideLinks(objects: Map<number, Uint8Array>, documentId: number, before: number[], after: number[]) {
  if (before.every((id, i) => after[i] === id)) return;
  const document = recordAt(objects.get(documentId)!, 0);
  const atoms = records(document);
  const list = atoms.find(r => r.type === R.ExternalList);
  if (!list) return;
  const deleted = new Set<number>();
  const moved: LinkChanges['moved'] = new Map();
  const positions = new Map(after.map((id, i) => [id, i + 1]));
  const originals = new Set(before);
  const links = records(list).map(item => {
    if (item.type !== R.Hyperlink) return raw(item);
    const fields = records(item);
    const key = field(fields.find(r => r.type === R.HyperlinkAtom), 0);
    const location = fields.find(r => r.type === R.CString && r.instance === 3);
    if (!key || !location || fields.some(r => r.type === R.CString && (r.instance === 1 || r.instance === 2)
      && utf16.decode(r.bytes).replace(/\0/g, ''))) return raw(item);
    const match = /^(\d+),(\d+)(,[\s\S]*)?$/.exec(utf16.decode(location.bytes));
    if (!match) return raw(item);
    const id = Number(match[1]) || before[Number(match[2]) - 1];
    if (!originals.has(id)) return raw(item);
    const page = positions.get(id);
    if (!page) {
      deleted.add(key);
      return raw(item);
    }
    if (page === Number(match[2])) return raw(item);
    moved.set(key, { id, page });
    const title = (match[3] ?? '').replace(/^,Slide \d+(\0*)$/, `,Slide ${page}$1`);
    const target = utf16le(`${id},${page}${title}`);
    return replace(item, concat(fields.map(r => r === location ? replace(r, target) : raw(r))));
  });
  objects.set(documentId, replace(document, concat(atoms.map(r => r === list ? replace(r, concat(links)) : raw(r)))));
  if (deleted.size) {
    for (const [id, bytes] of objects) objects.set(id, stripActions(recordAt(bytes, 0), deleted));
  }
  return { moved, deleted };
}
