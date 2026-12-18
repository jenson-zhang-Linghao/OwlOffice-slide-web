import type { EditableSlide } from '../edit-session';
import type { Fill, Insets, SlideObject, TextBody } from '../model';
import { ArtStore, Properties } from './ppt-art';
import { atom, concat, container, longs, raw, replace, TextWriter, words } from './ppt-binary';
import { cropKeys, geometry, Property as P, shapeData } from './ppt-drawing';
import { numberStyles, writeTextTags, patchTags } from './ppt-text-tags';
import { maskedSource, writeMask } from './ppt-picture';
import { copyActions, textActions } from './ppt-links';
import { externalId } from './ppt-chart';
import { chartPreview, type ChartStore } from './ppt-chart-write';
import { originalTables } from './ppt-table';
import type { TableObject } from '../table-edit';
import { tableGroup } from './ppt-table-write';
import { field, RecordType as R, recordAt, records, type PptRecord } from './ppt-records';

const DG = 0xf008;
const position = (r: PptRecord) => String(r.bytes.byteOffset);
const shapeTypes = new Map([...geometry].map(([id, name]) => [name, id]));
shapeTypes.set('rect', 1);

function box(frame: { x: number; y: number; width: number; height: number }, client = false) {
  const { x, y, width, height } = frame;
  const values = [client ? y : x, client ? x : y, x + width, y + height].map(v => Math.round(v * 6));
  return client && values.every(n => n >= -32768 && n <= 32767) ? words(...values) : longs(...values);
}

function background(id: number, fill: Fill | undefined, art: ArtStore) {
  const props = new Properties();
  props.fill(fill ?? { kind: 'solid', color: '#ffffff' }, art);
  props.stroke();
  return container(R.ShapeContainer, [atom(R.Shape, longs(id, 0xc00), 2, 1), props.encode()]);
}

export class DrawingWriter {
  private readonly children: PptRecord[];
  private readonly drawing: number;
  private lastId: number;
  readonly shapeIds = new Map<number, number>();
  readonly checks = new Map<number, {
    text?: TextBody; fill?: Fill; crop?: Insets; mask?: number; table?: TableObject;
    image?: { key: number; index: number; uid: Uint8Array }; chartId?: number;
  }>();
  readonly animation: { targets?: number[] } = {};
  readonly outlineStyles = new Map<number, Uint8Array | undefined>();
  private readonly originals = new Map<string, SlideObject>();

  constructor(private art: ArtStore, private text: TextWriter, private stream: Uint8Array,
    original: PptRecord | undefined, private copy: boolean, private outlines: Uint8Array[], private charts?: ChartStore,
    private sourceOutlines?: Map<number, Uint8Array[]>) {
    this.children = records(records(original).find(r => r.type === R.DrawingContainer));
    const header = this.children.find(r => r.type === DG);
    this.drawing = !copy && header ? header.instance : art.newDrawing();
    this.lastId = copy ? 0 : field(header, 4) ?? 0;
  }

  private id(old?: number) {
    if (old && !this.copy) return old;
    this.lastId = this.art.shapeId(this.drawing);
    if (old) this.shapeIds.set(old, this.lastId);
    return this.lastId;
  }

  private checkImage(id: number, key: number, index: number | undefined) {
    if (index === undefined) return;
    this.checks.set(id, { ...this.checks.get(id), image: { key, index, uid: this.art.imageUid(index)! } });
  }

  private shape(object: SlideObject, child: boolean, tableProperties?: Uint8Array, table?: TableObject): Uint8Array {
    const { origin, frame } = object;
    const original = origin && this.originals.get(origin.path);
    if (object.kind === 'table') {
      const { group, properties } = tableGroup(object, original?.kind === 'table' ? original : undefined);
      return this.shape(group, child, properties, object);
    }
    const entry = origin && recordAt(this.stream, Number(origin.path) - 8);
    const group = object.kind === 'group';
    const node = group ? records(entry)[0] : entry;
    const data = node && shapeData(node);
    const clone = origin?.copyPart !== undefined;
    const id = this.id(clone ? undefined : data?.id);
    if (table && tableProperties) this.checks.set(id, { table });
    const props = new Properties(data?.propertyTable);
    let flags = (data?.flags ?? (group ? 0x201 : 0xa00)) & ~(64 | 128 | 2);
    flags |= (child ? 2 : 0) | (frame.flipX ? 64 : 0) | (frame.flipY ? 128 : 0);
    if (frame.rotation !== original?.frame.rotation) props.set(P.rotation, frame.rotation * 180 * 65536 / Math.PI);
    const children = data?.children ?? [];
    const oldBox = children.find(r => r.type === R.ClientTextbox);
    let textbox = oldBox && raw(oldBox);
    let type = data?.type;
    let chartId: number | undefined;
    const sourceData = children.find(r => r.type === R.ClientData);
    const metadata = clone ? copyActions(sourceData) : sourceData;
    let clientData = metadata && raw(metadata);
    if (object.kind === 'shape') {
      const old = original?.kind === 'shape' ? original : undefined;
      if (!old || old.geometry !== object.geometry) type = object.textBox ? 202 : shapeTypes.get(object.geometry) ?? 1;
      if (!data || old?.fill !== object.fill) {
        props.fill(object.fill, this.art);
        if (object.fill?.kind === 'linear' && object.fill.stops.length > 2) this.checks.set(id, { fill: object.fill });
        if (object.fill?.kind === 'image') this.checks.set(id, { crop: object.fill.crop });
      }
      if (!data || old?.stroke !== object.stroke) props.stroke(object.stroke);
      if (old?.text !== object.text || clone) {
        const body = object.text;
        const fields = records(oldBox);
        const ref = field(fields.find(r => r.type === R.OutlineTextRef), 0);
        const outlines = clone ? this.sourceOutlines?.get(Number(origin.copyPart)) : this.outlines;
        const outline = ref === undefined ? undefined : outlines?.[ref];
        const source = outline && oldBox ? records({ ...oldBox, bytes: outline }) : fields;
        const kind = field(source.find(r => r.type === R.TextHeader), 0);
        const encoded = textActions(source, this.text.encode(body ?? '', clone ? 4 : kind ?? 4), object.textEdits, clone);
        const style9 = numberStyles(body);
        if (ref !== undefined && this.outlines[ref] && !clone) {
          this.outlines[ref] = encoded;
          this.outlineStyles.set(ref, style9);
          clientData = writeTextTags(metadata, body, encoded, undefined);
        } else {
          textbox = body ? atom(R.ClientTextbox, encoded, 15) : undefined;
          clientData = writeTextTags(metadata, body, encoded, style9);
        }
        if (body) {
          this.checks.set(id, { ...this.checks.get(id), text: body });
          if (body.direction || old?.text?.direction)
            props.set(P.textFlow, body.direction === 'eaVert' ? 1 : body.direction === 'vert270' ? 2 : body.direction === 'vert' ? 3 : 0);
          props.set(P.textWrap, body.wrap ? 0 : 2);
          props.set(P.textAnchor, body.anchor === 'ctr' ? 1 : body.anchor === 'b' ? 2 : 0);
          [P.textTop, P.textRight, P.textBottom, P.textLeft].forEach((key, i) => props.set(key, body.padding[i] * 9525));
        }
      }
    } else if (object.kind === 'chart') {
      flags |= 16;
      type = 75;
      const existing = !clone && !this.copy ? externalId(children) : undefined;
      if (!existing || object.edited || original?.kind !== 'chart' ||
        object.series !== original.series || object.categories !== original.categories || object.title !== original.title) {
        chartId = this.charts!.bind(object, existing);
        props.set(P.image, this.art.picture(chartPreview(object), undefined, existing ? data?.properties.get(P.image) : undefined), true);
        props.set(0x10b, chartId);
        props.set(P.fillType, 3);
        props.stroke();
      }
    } else if (object.kind === 'picture') {
      const oldFill = data?.properties.get(P.fillImage);
      const oldImage = maskedSource(sourceData, oldFill, i => this.art.imageUid(i));
      const geometryId = object.geometry && object.geometry !== 'rect' ? shapeTypes.get(object.geometry) : undefined;
      this.checks.set(id, { crop: object.fill.crop, mask: geometryId });
      if (geometryId) {
        type = geometryId;
        const index = this.art.picture(object.embedded, object.fill.image);
        const reuse = oldImage === index && cropKeys
          .every((key, i) => ((data?.properties.get(key) ?? 0) | 0) === Math.round(object.fill.crop[i] * 65536));
        const previous = !clone && !this.copy && oldImage === index && oldFill !== index ? oldFill : undefined;
        const fill = reuse ? oldFill! : this.art.preview(object.fill, index, previous);
        props.remove(P.image);
        props.fill(object.fill, this.art, fill);
        if (!data || !oldImage) props.stroke();
        clientData = writeMask(metadata, { original: index, fill,
          originalUid: this.art.imageUid(index)!, fillUid: this.art.imageUid(fill)! });
      } else {
        if (!data || oldImage || object.geometry === 'rect') type = 75;
        if (object.embedded || !data || oldImage)
          props.set(P.image, this.art.picture(object.embedded, object.fill.image), true);
        if (!data || oldImage) {
          props.fill(undefined, this.art);
          props.remove(P.fillImage);
          props.set(P.fillType, 3);
          props.stroke();
          if (oldImage) clientData = writeMask(metadata);
        }
        props.crop(object.fill.crop);
      }
    } else if (!group) throw new Error('Unsupported object in PPT');
    if (chartId !== undefined) this.checks.set(id, { chartId });
    if (this.checks.get(id)?.crop || chartId !== undefined) {
      const key = chartId !== undefined || (object.kind === 'picture' && !this.checks.get(id)?.mask) ? P.image : P.fillImage;
      this.checkImage(id, key, props.imageRef(key));
    }
    const layer = table ?? object;
    if (layer.hidden !== undefined) {
      const flags = data?.properties.get(P.groupFlags) ?? 0;
      props.set(P.groupFlags, (flags & ~2) | 0x20000 | (layer.hidden ? 2 : 0));
    }
    if (layer.layerName || layer.locked !== undefined) {
      const value = layer.layerName || layer.locked
        ? concat([Uint8Array.of(Number(!!layer.locked)), new TextEncoder().encode(layer.layerName ?? '')]) : undefined;
      clientData = patchTags(clientData && recordAt(clientData, 0), R.ClientData, new Map([['OWLOFFICE_LAYER_1', value]]));
    }
    const result: Uint8Array[] = [];
    if (group) result.push(atom(R.GroupBounds, box(object.childFrame), 1));
    result.push(atom(R.Shape, longs(id, flags), 2, type ?? 0), props.encode());
    const known = new Set<number>([R.Shape, R.ShapeProperties, R.GroupBounds, R.ChildAnchor, R.ClientAnchor,
      R.ClientTextbox, R.ClientData]);
    if (tableProperties) {
      known.add(R.TertiaryProperties);
      result.push(tableProperties);
    }
    result.push(...children.filter(r => !known.has(r.type)).map(raw));
    result.push(atom(child ? R.ChildAnchor : R.ClientAnchor, box(frame, !child)));
    if (chartId !== undefined) {
      const other = records(clientData && recordAt(clientData, 0)).filter(r => r.type !== R.ExternalRef).map(raw);
      result.push(container(R.ClientData, [atom(R.ExternalRef, longs(chartId)), ...other]));
    } else if (clientData) result.push(clientData);
    if (textbox) result.push(textbox);
    const head = container(R.ShapeContainer, result);
    if (!group) return head;
    const oldGroup = original?.kind === 'table' ? originalTables.get(original.grid)?.group : original;
    const oldChildren = oldGroup?.kind === 'group' ? oldGroup.children : [];
    if (clone || tableProperties) {
      for (const obj of oldChildren) if (obj.origin) this.originals.set(obj.origin.path, obj);
      return container(R.ShapeGroup, [head, ...object.children.map(obj => this.shape(obj, true))]);
    }
    return container(R.ShapeGroup, [head, ...this.objects(object.children, oldChildren, records(entry).slice(1), true)]);
  }

  private objects(objects: SlideObject[], originals: SlideObject[], entries: PptRecord[], child = false) {
    for (const obj of originals) if (obj.origin) this.originals.set(obj.origin.path, obj);
    const known = new Set(originals.map(obj => obj.origin?.path));
    const output = objects.map(obj => {
      const path = obj.origin?.path;
      if (path && known.has(path) && !this.copy && this.originals.get(path) === obj) return raw(recordAt(this.stream, Number(path) - 8));
      return this.shape(obj, child);
    });
    // Unrendered objects, including OLE objects, keep their original z-order.
    entries.forEach((r, i) => {
      if (!known.has(position(r))) output.splice(i, 0, this.preserve(r));
    });
    return output;
  }

  private preserve(r: PptRecord): Uint8Array {
    if (!this.copy) return raw(r);
    if (r.type === R.Shape) return replace(r, longs(this.id(field(r, 0)), field(r, 4)!));
    if (r.type === R.ShapeContainer || r.type === R.ShapeGroup)
      return replace(r, concat(records(r).map(item => this.preserve(item))));
    return raw(r);
  }

  private finish(parts: Uint8Array[]) {
    const countShapes = (node: PptRecord): number => node.type === R.ShapeContainer ? 1 :
      node.type === R.ShapeGroup ? records(node).reduce((sum, r) => sum + countShapes(r), 0) : 0;
    const count = parts.reduce((sum, bytes) => sum + countShapes(recordAt(bytes, 0)), 0);
    const old = this.children.find(r => r.type === DG);
    this.art.shapeCount += count - (this.copy ? 0 : field(old, 0) ?? 0);
    const dg = atom(DG, longs(count, this.lastId), 0, this.drawing);
    return container(R.Drawing, [container(R.DrawingContainer, [dg, ...parts])]);
  }

  private root() {
    return container(R.ShapeContainer, [atom(R.GroupBounds, longs(0, 0, 0, 0), 1), atom(R.Shape, longs(this.id(), 5), 2)]);
  }

  private background(id: number, fill?: Fill) {
    if (fill?.kind === 'linear' && fill.stops.length > 2) this.checks.set(id, { fill });
    if (fill?.kind === 'image') {
      this.checks.set(id, { crop: fill.crop });
      this.checkImage(id, P.fillImage, this.art.picture(fill.embedded, fill.image));
    }
    return background(id, fill, this.art);
  }

  slide(slide: EditableSlide) {
    const group = this.children.find(r => r.type === R.ShapeGroup);
    const [head, ...items] = records(group);
    const root = head ? this.preserve(head) : this.root();
    const parts: Uint8Array[] = [container(R.ShapeGroup, [root, ...this.objects(slide.objects, slide.source?.original.objects ?? [], items)])];
    let hasBackground = false;
    for (const item of this.children) {
      if (item === group || item.type === DG) continue;
      if (item.type === R.ShapeContainer && shapeData(item).flags & 1024) {
        hasBackground = true;
        if (slide.backgroundOverride !== undefined || slide.background !== slide.source?.original.background) {
          parts.push(this.background(this.id(shapeData(item).id), slide.background));
          continue;
        }
      }
      parts.push(this.preserve(item));
    }
    if (!hasBackground) parts.push(this.background(this.id(), slide.background));
    return this.finish(parts);
  }

  notes(value: string, changed: boolean) {
    let found = false;
    const textbox = () => atom(R.ClientTextbox, this.text.encode(value, 2), 15);
    const group = this.children.find(r => r.type === R.ShapeGroup);
    const shapes = records(group).map(r => {
      if (r.type !== R.ShapeContainer || !changed) return this.preserve(r);
      const children = records(r);
      const old = children.find(c => c.type === R.ClientTextbox);
      const ph = records(children.find(c => c.type === R.ClientData)).find(c => c.type === R.Placeholder);
      if (ph?.bytes[4] !== 12 && field(records(old).find(c => c.type === R.TextHeader), 0) !== 2) return this.preserve(r);
      found = true;
      return container(R.ShapeContainer, [...children.filter(c => c !== old).map(c => this.preserve(c)), textbox()]);
    });
    if (!group) shapes.push(this.root());
    if (!found && value && changed) {
      shapes.push(container(R.ShapeContainer, [atom(R.Shape, longs(this.id(), 0xa00), 2, 202),
        atom(R.ClientAnchor, words(2736, 432, 3888, 5328)),
        container(R.ClientData, [atom(R.Placeholder, longs(1, 12))]), textbox()]));
    }
    const parts = [container(R.ShapeGroup, shapes), ...this.children.filter(r => r !== group && r.type !== DG).map(r => this.preserve(r))];
    if (!group) parts.push(background(this.id(), undefined, this.art));
    return this.finish(parts);
  }
}
