import type { EditablePresentation, EditableSlide } from '../edit-session';
import type { PptxSource } from '../pptx';
import { backgroundBitmap } from '../background-fill';
import type { Fill, ImageFill } from '../model';
import { pptMime } from '../save';
import { CompoundFile, binaryView } from './compound-file';
import { getFonts } from './ppt';
import { ArtStore } from './ppt-art';
import { atom, concat, container, longs, raw, replace, TextWriter } from './ppt-binary';
import { drawingRecords, masterShapes, Property as P, shapeData } from './ppt-drawing';
import { maskedSource } from './ppt-picture';
import { validatePpt, type PageCheck } from './ppt-validate';
import { OutlineStyles } from './ppt-text-tags';
import { ChartStore } from './ppt-chart-write';
import { rebindAnimation } from './ppt-animation';
import { updateSlideLinks } from './ppt-links';
import { DrawingWriter } from './ppt-drawing-write';
import { currentUserStream, field, liveDocument, RecordType as R, recordAt, records, type PptRecord } from './ppt-records';

const NOTES_ATOM = 0x3f1;
const find = (parent: PptRecord | undefined, type: number) => records(parent).find(r => r.type === type);

interface Reference {
  persist: number;
  id: number;
  header: PptRecord;
  extra: Uint8Array[];
  outlines: Uint8Array[];
}

// Text can be inline in a drawing or referenced by index in SlideListWithText.
function references(list?: PptRecord) {
  const result: Reference[] = [];
  let current: Reference | undefined;
  let parts: Uint8Array[] = [];
  function finish() {
    if (current && parts.length) current.outlines.push(concat(parts));
    parts = [];
  }
  for (const r of records(list)) {
    if (r.type === R.SlidePersist) {
      finish();
      current = { header: r, persist: field(r, 0)!, id: field(r, 12)!, extra: [], outlines: [] };
      result.push(current);
    } else if (r.type === R.TextHeader) {
      finish();
      parts.push(raw(r));
    } else if (parts.length) parts.push(raw(r));
    else current?.extra.push(raw(r));
  }
  finish();
  return result;
}

function reference(ref: Reference | undefined, persist: number, id: number, outlines: Uint8Array[]) {
  const header = ref?.header.bytes.slice() ?? longs(0, 4, 0, 0, 0);
  const view = binaryView(header);
  view.setUint32(0, persist, true);
  view.setUint32(12, id, true);
  return concat([atom(R.SlidePersist, header), ...(ref?.extra ?? []), ...outlines]);
}

function samePage(s: EditableSlide) {
  const original = s.source?.original;
  return original && !s.duplicate && s.objects === original.objects && s.background === original.background
    && s.backgroundOverride === undefined && s.hideMaster === original.hideMaster
    && s.notes === original.notes && s.hidden === original.hidden;
}

function pageBytes(slide: EditableSlide, original: PptRecord | undefined, donor: PptRecord, notesId: number,
  drawing: Uint8Array, writer?: DrawingWriter) {
  const children = records(original);
  const definition = find(original, R.SlideAtom);
  const master = field(find(donor, R.SlideAtom), 12) ?? 0;
  const bytes = definition?.bytes.slice() ?? longs(16, 0, 0, master, 0, 7);
  binaryView(bytes).setUint32(16, notesId, true);
  if (slide.backgroundOverride === null) bytes[20] |= 4;
  else if (slide.backgroundOverride || slide.background !== slide.source?.original.background) bytes[20] &= ~4;
  if (slide.hideMaster !== slide.source?.original.hideMaster) bytes[20] = (bytes[20] & ~1) | Number(!slide.hideMaster);
  const result: Uint8Array[] = [atom(R.SlideAtom, bytes, 2)];
  const show = find(original, R.SlideShowInfo);
  if (show || slide.hidden) {
    const info = show?.bytes.slice() ?? longs(0, 0, 0x100000, 0);
    info[10] = (info[10] & ~4) | (slide.hidden ? 4 : 0);
    result.push(atom(R.SlideShowInfo, info));
  }
  for (const child of children) {
    if (child.type === R.SlideAtom || child.type === R.SlideShowInfo) continue;
    if (child.type === R.ProgTags && writer) result.push(rebindAnimation(child, children, drawing, writer.shapeIds, writer.animation));
    else result.push(child.type === R.Drawing ? drawing : raw(child));
  }
  if (!find(original, R.Drawing)) result.push(drawing);
  if (!original) result.push(...records(donor).filter(r => r.type === R.ColorScheme).map(raw));
  return container(R.Slide, result);
}

// Write one current snapshot. All offsets are relative to PowerPoint Document,
// never to the enclosing CFB file. Unchanged persist objects keep their bytes.
function snapshot(objects: Map<number, Uint8Array>, newest: PptRecord, current: Uint8Array, first: number) {
  const parts: Uint8Array[] = [], directory: Uint8Array[] = [];
  let offset = 0, highest = 0;
  for (const [id, bytes] of [...objects].sort(([a], [b]) => a - b)) {
    if (!id || id >= 0xfffff) throw new RangeError('Invalid PPT persist ID');
    directory.push(longs(0x100000 | id, offset));
    parts.push(bytes);
    offset += bytes.length;
    highest = id;
  }
  const edit = newest.bytes.slice();
  const view = binaryView(edit);
  view.setUint32(0, first, true);
  view.setUint32(8, 0, true);
  view.setUint32(12, offset, true);
  view.setUint32(20, highest + 1, true);
  const index = atom(R.PersistDirectory, concat(directory));
  binaryView(current).setUint32(16, offset + index.length, true);
  return concat([...parts, index, replace(newest, edit)]);
}

// The BLIP reference count can be stale after duplication. Check the live
// drawings (including notes, masters and unrendered shapes) and pending copies
// before recycling any cropped bitmap. Original images must never be recycled.
function privateMaskFills(deck: EditablePresentation, stream: Uint8Array,
  { offsets, lookup }: ReturnType<typeof liveDocument>, art: ArtStore) {
  const candidates = new Set<number>(), protectedIds = new Set<number>();
  for (const id of offsets.keys()) {
    const page = lookup(id);
    if (!page || (page.type !== R.Slide && page.type !== R.Notes && page.type !== R.MainMaster)) continue;
    for (const shape of masterShapes(drawingRecords(records(page))).values()) {
      const picture = shape.properties.get(P.image);
      if (picture) protectedIds.add(picture);
      const fill = shape.properties.get(P.fillImage);
      if (!fill) continue;
      const data = shape.children.find(c => c.type === R.ClientData);
      const original = maskedSource(data, fill, i => art.imageUid(i));
      if (original) protectedIds.add(original);
      if (!original || candidates.has(fill)) protectedIds.add(fill);
      else candidates.add(fill);
    }
  }
  function protectCopies(objects: EditableSlide['objects'], duplicate: boolean) {
    for (const object of objects) {
      const copy = duplicate || object.origin?.copyPart !== undefined;
      if (object.kind === 'group') protectCopies(object.children, copy);
      if (!copy || object.kind !== 'picture' || !object.origin) continue;
      const shape = shapeData(recordAt(stream, Number(object.origin.path) - 8));
      const fill = shape.properties.get(P.fillImage);
      if (fill) protectedIds.add(fill);
    }
  }
  for (const slide of deck.slides) protectCopies(slide.objects, !!slide.duplicate);
  for (const id of protectedIds) candidates.delete(id);
  return candidates;
}

export async function writePpt(deck: EditablePresentation, source: PptxSource) {
  if (deck.slides.length === source.slides.length &&
    deck.slides.every((s, i) => s.source === source.slides[i] && samePage(s))) {
    return new Blob([source.data], { type: pptMime });
  }
  const converted = new Map<Fill, ImageFill>();
  const slides = deck.slides.slice();
  for (const [index, slide] of slides.entries()) {
    const fill = slide.background;
    if (fill?.kind !== 'pattern' && !(fill?.kind === 'image' && (fill.tile || fill.inset.some(Boolean)))) continue;
    let image = converted.get(fill);
    if (!image) {
      image = await backgroundBitmap(deck.width, deck.height, fill);
      converted.set(fill, image);
    }
    slides[index] = { ...slide, background: image, backgroundOverride: image };
  }
  deck = { ...deck, slides };
  const file = new CompoundFile(source.data);
  const stream = file.read('PowerPoint Document')!, current = currentUserStream(file.read('Current User')!);
  const live = liveDocument(stream, current);
  const { document, documentId, lookup, offsets, newest } = live;
  const atoms = records(document);
  const list = (instance: number) => atoms.find(r => r.type === R.SlideList && r.instance === instance);
  const styles = new OutlineStyles(atoms);
  const pages = references(list(0)), notes = references(list(2));
  const byPersist = new Map(pages.map(p => [p.persist, p]));
  const sourceOutlines = new Map(pages.map(p => [p.persist, p.outlines]));
  const slideIds: number[] = [];
  const byNotes = new Map(notes.map(p => [p.id, p]));
  const donor = lookup(pages[0].persist)!;
  const art = new ArtStore(find(document, R.DrawingGroup), file.readView('Pictures'),
    store => privateMaskFills(deck, stream, live, store));
  const text = new TextWriter(getFonts(atoms));
  const objects = new Map<number, Uint8Array>();
  let persist = 0, nextId = 255, first = 0;
  for (const id of offsets.keys()) {
    persist = Math.max(persist, id);
    objects.set(id, raw(lookup(id)!));
  }
  const charts = new ChartStore(find(document, R.ExternalList), () => ++persist, stream,
    source.slides.flatMap(s => s.original.objects), deck.slides.flatMap(s => s.duplicate ? [] : s.objects));
  art.removePreviews(charts.removedPreviews);
  const removed = new Set<number>();
  for (const ref of [...pages, ...notes]) {
    objects.delete(ref.persist);
    removed.add(ref.persist);
    nextId = Math.max(nextId, ref.id);
  }
  const checks: PageCheck[] = [];
  const slideList: Uint8Array[] = [], noteList: Uint8Array[] = [];
  for (const slide of deck.slides) {
    const ref = byPersist.get(Number(slide.source?.part));
    const original = lookup(ref?.persist);
    const copy = !!slide.duplicate;
    const id = ref && !copy ? ref.id : ++nextId;
    const pid = ref && !copy ? ref.persist : ++persist;
    first ||= id;
    slideIds.push(id);
    const oldNote = byNotes.get(field(find(original, R.SlideAtom), 16) ?? 0);
    let noteId = 0;
    if (oldNote || slide.notes) {
      const note = lookup(oldNote?.persist);
      noteId = oldNote && !copy ? oldNote.id : id;
      const npid = oldNote && !copy ? oldNote.persist : ++persist;
      noteList.push(reference(oldNote, npid, noteId, oldNote?.outlines ?? []));
      removed.delete(npid);
      const changed = slide.notes !== slide.source?.original.notes;
      if (note && !copy && !changed) objects.set(npid, raw(note));
      else {
        const def = find(note, NOTES_ATOM)?.bytes.slice() ?? longs(0, 3);
        binaryView(def).setUint32(0, id, true);
        const writer = new DrawingWriter(art, text, stream, find(note, R.Drawing), copy, []);
        const drawing = writer.notes(slide.notes ?? '', changed);
        const others = records(note ?? donor).filter(r => note ? r.type !== NOTES_ATOM && r.type !== R.Drawing
          : r.type === R.ColorScheme);
        objects.set(npid, container(R.Notes, [atom(NOTES_ATOM, def, 1), drawing, ...others.map(raw)]));
      }
    }
    const outlines = ref?.outlines.slice() ?? [];
    let writer: DrawingWriter | undefined;
    removed.delete(pid);
    if (original && samePage(slide)) objects.set(pid, raw(original));
    else {
      const oldDrawing = find(original, R.Drawing);
      let drawing: Uint8Array;
      if (oldDrawing && !copy && slide.objects === slide.source?.original.objects &&
        slide.background === slide.source.original.background && slide.backgroundOverride === undefined) {
        drawing = raw(oldDrawing);
      } else {
        writer = new DrawingWriter(art, text, stream, oldDrawing, copy, outlines, charts, sourceOutlines);
        drawing = writer.slide(slide);
      }
      objects.set(pid, pageBytes(slide, original, donor, noteId, drawing, writer));
    }
    checks.push({ persist: pid, slideId: id, hidden: !!slide.hidden, shapes: writer?.checks,
      animationTargets: writer?.animation.targets,
      remapped: writer?.animation.targets && new Set(writer.shapeIds.values()),
      notes: slide.notes !== slide.source?.original.notes ? slide.notes ?? '' : undefined });
    styles.append(id, ref?.id ?? id, outlines, writer?.outlineStyles ?? new Map());
    slideList.push(reference(ref, pid, id, outlines));
  }
  for (const id of removed) {
    const dg = drawingRecords(records(lookup(id))).find(r => r.type === 0xf008);
    if (dg) { art.drawingCount--; art.shapeCount -= field(dg, 0) ?? 0; }
  }
  const external = await charts.finish(objects);
  const info = styles.finish();
  const output = atoms.map(r => {
    if (r.type === R.DocInfo && info) return info;
    if (r.type === R.ExternalList && external) return external;
    if (r.type === R.SlideList && r.instance === 0) return container(R.SlideList, slideList);
    if (r.type === R.SlideList && r.instance === 2) return container(R.SlideList, noteList, 2);
    if (r.type === R.DrawingGroup) return art.encode();
    if (r.type === R.Environment && text.added.length) {
      const children = records(r);
      const result = children.map(c => c.type === R.FontCollection ?
        replace(c, concat([c.bytes, ...text.added])) : raw(c));
      if (!children.some(c => c.type === R.FontCollection)) result.unshift(container(R.FontCollection, text.added));
      return replace(r, concat(result));
    }
    return raw(r);
  });
  if (!list(2) && noteList.length) output.splice(atoms.indexOf(list(0)!) + 1, 0, container(R.SlideList, noteList, 2));
  if (info && !find(document, R.DocInfo)) output.splice(atoms.indexOf(list(1) ?? list(0)!) + (list(1) ? 1 : 0), 0, info);
  if (!find(document, R.DrawingGroup)) output.splice(atoms.indexOf(list(1) ?? list(0)!), 0, art.encode());
  if (external && !find(document, R.ExternalList)) output.splice(1, 0, external);
  objects.set(documentId, replace(document, concat(output)));
  const links = updateSlideLinks(objects, documentId, pages.map(p => p.id), slideIds);
  const data = snapshot(objects, newest, current, first);
  const changes = new Map<string, Uint8Array>([['PowerPoint Document', data], ['Current User', current]]);
  if (art.pictures.length) changes.set('Pictures', concat(art.pictures));
  const result = file.replaceStreams(changes);
  validatePpt(result, checks, { links, charts: charts.written });
  return new Blob([result], { type: pptMime });
}
