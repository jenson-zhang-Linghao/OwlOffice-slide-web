import type { EmbeddedPicture, Fill, ImageFill, Insets, Stroke } from '../model';
import { croppedPreview } from './ppt-picture';
import { binaryView } from './compound-file';
import { atom, colorRef, concat, container, longs, raw, words } from './ppt-binary';
import { complexProperties } from './ppt-geometry';
import { cropKeys, imageIndices, Property as P } from './ppt-drawing';
import { field, RecordType as R, records, type PptRecord } from './ppt-records';

function opacity(color: string) {
  const match = /^rgba\([^,]+,[^,]+,[^,]+,\s*([\d.]+)\s*\)$/i.exec(color);
  return match && Number.isFinite(+match[1]) ? Math.round(Math.min(1, Math.max(0, +match[1])) * 65536) : 65536;
}

// OfficeArtFOPT stores fixed entries first and variable data in property order.
// Keep unknown flags, paths, names and other complex properties intact.
export class Properties {
  private readonly values = new Map<number, { key: number; value: number }>();
  private complex: Uint8Array;

  constructor(private readonly table?: PptRecord) {
    // Leave the variable data untouched unless a complex property changes.
    this.complex = table?.bytes.subarray(table.instance * 6) ?? new Uint8Array();
    if (!table) return;
    const view = binaryView(table.bytes);
    for (let at = 0; at < table.instance * 6; at += 6) {
      const key = view.getUint16(at, true);
      this.values.set(key & 0x3fff, { key, value: view.getUint32(at + 2, true) });
    }
  }

  set(id: number, value: number, image = false) {
    if ((this.values.get(id)?.key ?? 0) & 0x8000) throw new Error('Cannot replace a complex PPT property');
    this.values.set(id, { key: image ? id | 0x4000 : id, value });
  }

  imageRef(key: number) {
    return this.values.get(key)?.value;
  }

  remove(id: number) {
    if (!((this.values.get(id)?.key ?? 0) & 0x8000)) this.values.delete(id);
  }

  crop(crop: Insets) {
    cropKeys.forEach((key, i) => this.set(key, crop[i] * 65536));
  }

  private shadeColors(bytes?: Uint8Array) {
    const key = P.fillShadeColors;
    if (!bytes && !this.values.has(key)) return;
    const parts = complexProperties(this.table);
    // Preserve the original lengths (some exclude the array header), unknown
    // property payloads and any trailing padding when inserting or removing stops.
    const original = this.table?.bytes.subarray(this.table.instance * 6) ?? new Uint8Array();
    let end = 0;
    for (const data of parts.values()) end += data.length;
    if (this.table && [...this.values.values()].some(v => (v.key & 0x8000) && !parts.has(v.key & 0x3fff)))
      throw new Error('Invalid PPT property table');
    if (bytes) {
      parts.set(key, bytes);
      this.values.set(key, { key: key | 0x8000, value: bytes.length });
    } else {
      parts.delete(key);
      this.values.delete(key);
    }
    this.complex = concat([...Array.from(parts).sort(([a], [b]) => a - b).map(([, data]) => data), original.subarray(end)]);
  }

  private toggle(id: number, bit: number, enabled: boolean) {
    const value = this.values.get(id)?.value ?? 0;
    this.set(id, (value & ~bit) | (bit << 16) | (enabled ? bit : 0));
  }

  fill(fill: Fill | undefined, art: ArtStore, imageIndex?: number) {
    this.toggle(P.fillFlags, 16, !!fill);
    if (fill?.kind !== 'linear') this.shadeColors();
    if (!fill) return;
    if (fill.kind === 'image') {
      this.set(P.fillType, 3);
      this.set(P.fillImage, imageIndex ?? art.picture(fill.embedded, fill.image), true);
      this.crop(fill.crop);
      this.set(P.fillOpacity, (fill.opacity ?? 1) * 65536);
    } else if (fill.kind === 'linear') {
      this.set(P.fillType, fill.scaled ? 7 : 4);
      // Office uses a vertical reference vector. Keep the angle negative
      // because the zero-angle encoding swaps the two endpoint colors.
      const degrees = Math.round(fill.angle * 180 * 65536 / Math.PI);
      const turn = 360 * 65536;
      this.set(P.gradientAngle, -(((degrees - 90 * 65536) % turn + turn) % turn || turn));
      this.set(P.gradientFocus, 0);
      const stops = fill.stops;
      if (stops.length < 2 || stops.length > 65535) throw new RangeError('Invalid PPT gradient');
      const array = stops.length > 2 || stops[0].offset !== 0 || stops[1].offset !== 1;
      const front = stops[0], back = stops.at(-1)!;
      this.set(P.fillColor, colorRef(front.color));
      this.set(P.fillBackColor, colorRef(back.color));
      this.set(P.fillOpacity, opacity(front.color));
      this.set(P.fillBackOpacity, opacity(back.color));
      this.shadeColors(array ? concat([words(stops.length, stops.length, 8), ...stops.map((stop, i) => {
        const offset = stop.offset ?? i / (stops.length - 1);
        if (!Number.isFinite(offset) || offset < 0 || offset > 1 || (i && offset < stops[i - 1].offset))
          throw new RangeError('Invalid PPT gradient position');
        return longs(colorRef(stop.color), offset * 65536);
      })]) : undefined);
    } else if (fill.kind === 'solid') {
      this.set(P.fillType, 0);
      this.set(P.fillColor, colorRef(fill.color));
      this.set(P.fillOpacity, opacity(fill.color));
    } else throw new Error('Unsupported PPT fill');
  }

  stroke(line?: Stroke) {
    this.toggle(P.lineFlags, 8, !!line);
    if (!line) return;
    this.set(P.lineColor, colorRef(line.color));
    this.set(P.lineOpacity, opacity(line.color));
    this.set(P.lineWidth, line.width * 9525);
    this.set(P.lineDash, line.dash.length ? 1 : 0);
    const arrows = ['', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'];
    this.set(P.startArrow, arrows.indexOf(line.start?.type ?? ''));
    this.set(P.endArrow, arrows.indexOf(line.end?.type ?? ''));
  }

  encode() {
    const values = [...this.values].sort(([a], [b]) => a - b).map(([, item]) => item);
    return atom(R.ShapeProperties, concat([...values.flatMap(v => [words(v.key), longs(v.value)]),
      this.complex]), 3, values.length);
  }
}

const DGG = 0xf006;

export class ArtStore {
  private clusters: { drawing: number; used: number }[] = [];
  private lastDrawing = 0;
  private nextShape = 1024;
  private readonly children: PptRecord[];
  private readonly images: Uint8Array[];
  private readonly previews = new WeakMap<ImageFill, number>();
  private readonly known = new Map<ArrayBuffer, number>();
  private readonly originalImages: number;
  private readonly discarded = new Map<number, number>();
  private replaced = false;
  private privateFills?: Set<number>;
  shapeCount: number;
  drawingCount: number;

  readonly pictures: Uint8Array[] = [];
  private pictureOffset: number;

  constructor(group: PptRecord | undefined, private readonly stream?: Uint8Array,
    private readonly findPrivateFills?: (art: ArtStore) => Set<number>) {
    this.pictureOffset = stream?.length ?? 0;
    this.children = records(records(group).find(r => r.type === R.DrawingGroupContainer));
    const dgg = this.children.find(r => r.type === DGG);
    this.shapeCount = field(dgg, 8) ?? 0;
    this.drawingCount = field(dgg, 12) ?? 0;
    if (dgg) {
      this.nextShape = field(dgg, 0)!;
      for (let at = 16; at + 8 <= dgg.bytes.length; at += 8) {
        const drawing = field(dgg, at)!;
        this.clusters.push({ drawing, used: field(dgg, at + 4)! });
        this.lastDrawing = Math.max(this.lastDrawing, drawing);
      }
    }
    this.images = records(this.children.find(r => r.type === R.BlipStore)).map(raw);
    this.originalImages = this.images.length;
  }

  newDrawing() {
    this.drawingCount++;
    return ++this.lastDrawing;
  }

  shapeId(drawing: number) {
    let index = this.clusters.findIndex(c => c.drawing === drawing && c.used < 1024);
    if (index < 0) index = this.clusters.push({ drawing, used: 0 }) - 1;
    const id = 1024 * (index + 1) + this.clusters[index].used++;
    this.nextShape = Math.max(this.nextShape, id + 1);
    return id;
  }

  // Reuse an unshared chart or mask preview slot
  // and compact its old bytes when a reopened presentation is edited again.
  private replaceable(index: number) {
    const entry = this.images[index - 1];
    if (!entry || index > this.originalImages || entry.length < 44) return false;
    const view = binaryView(entry);
    if (view.getUint16(2, true) !== R.BlipStoreEntry || view.getUint32(32, true) !== 1) return false;
    if (entry.length > 44 + entry[41]) return true;
    if (!this.stream) return false;
    const offset = view.getUint32(36, true), length = view.getUint32(28, true);
    if (offset + length > this.stream.length || length < 8 || this.discarded.has(offset)) return false;
    if (binaryView(this.stream).getUint32(offset + 4, true) + 8 !== length) return false;
    if (this.images.some(other => other !== entry && other.length === 44 && binaryView(other).getUint32(36, true) === offset)) return false;
    this.discarded.set(offset, length);
    return true;
  }

  // Only remove trailing slots. Renumbering earlier slots would invalidate
  // image references inside drawings that the editor does not understand.
  removePreviews(indices: Set<number>) {
    while (this.images.length && indices.has(this.images.length) && this.replaceable(this.images.length)) {
      this.images.pop();
      this.replaced = true;
    }
  }

  private compact() {
    if (!this.discarded.size || !this.stream) return;
    const ranges = [...this.discarded].sort(([a], [b]) => a - b);
    const chunks: Uint8Array[] = [];
    let at = 0;
    for (const [start, length] of ranges) {
      if (start < at) throw new Error('Overlapping PPT picture records');
      chunks.push(this.stream.subarray(at, start));
      at = start + length;
    }
    chunks.push(this.stream.subarray(at));
    this.pictures.splice(0, 1, ...chunks);
    for (const [i, entry] of this.images.entries()) {
      if (entry.length < 44 || entry.length !== 44 + entry[41]) continue;
      const offset = binaryView(entry).getUint32(36, true);
      let shift = 0;
      for (const [start, length] of ranges) {
        if (start >= offset) break;
        shift += length;
      }
      if (shift) {
        this.images[i] = entry.slice();
        binaryView(this.images[i]).setUint32(36, offset - shift, true);
      }
    }
  }

  // A page or shape copy shares its immutable fill. Reuse one cropped bitmap
  // per save even when the original image has not yet been written to disk.
  preview(fill: ImageFill, original: number, previous?: number) {
    const existing = this.previews.get(fill);
    if (existing) return existing;
    const crop = croppedPreview(fill);
    if (!crop) return original;
    let slot: number | undefined;
    if (previous && previous !== original) {
      this.privateFills ??= this.findPrivateFills?.(this);
      if (this.privateFills?.delete(previous)) slot = previous;
    }
    const index = this.picture(crop, undefined, slot);
    this.previews.set(fill, index);
    return index;
  }

  imageUid(index: number) {
    return this.images[index - 1]?.subarray(10, 26);
  }

  picture(picture: EmbeddedPicture | undefined, image?: HTMLImageElement, previous?: number) {
    if (!picture) {
      const existing = image ? imageIndices.get(image) ?? 0 : 0;
      if (existing > 0 && existing <= this.originalImages) return existing;
      throw new Error('PPT image data unavailable');
    }
    const known = this.known.get(picture.data);
    if (known) return known;
    const png = picture.extension === 'png', kind = png ? 6 : 5;
    const uid = crypto.getRandomValues(new Uint8Array(16));
    const blip = atom(png ? 0xf01e : 0xf01d, concat([uid, new Uint8Array([255]), new Uint8Array(picture.data)]),
      0, png ? 0x6e0 : 0x46a);
    // PPT normally stores image data in Pictures. Fall back to an inline
    // OfficeArt blip for compound files that have no such stream.
    const entry = atom(R.BlipStoreEntry, concat([new Uint8Array([kind, kind]), uid, words(0),
      longs(blip.length, 1, this.pictureOffset, 0), this.stream ? new Uint8Array() : blip]), 2, kind);
    if (this.stream) {
      if (!this.pictures.length) this.pictures.push(this.stream);
      this.pictures.push(blip);
      this.pictureOffset += blip.length;
    }
    let id: number;
    if (previous && this.replaceable(previous)) {
      id = previous;
      this.images[id - 1] = entry;
      this.replaced = true;
    } else id = this.images.push(entry);
    this.known.set(picture.data, id);
    return id;
  }

  encode() {
    this.compact();
    const dgg = atom(DGG, concat([longs(this.nextShape, this.clusters.length + 1, this.shapeCount, this.drawingCount),
      ...this.clusters.map(c => longs(c.drawing, c.used))]));
    const parts = this.children.map(r => {
      if (r.type === DGG) return dgg;
      if (r.type === R.BlipStore && (this.replaced || this.images.length !== this.originalImages))
        return container(R.BlipStore, this.images, this.images.length);
      return raw(r);
    });
    if (!this.children.some(r => r.type === DGG)) parts.unshift(dgg);
    if (this.images.length && !this.children.some(r => r.type === R.BlipStore))
      parts.splice(1, 0, container(R.BlipStore, this.images, this.images.length));
    return container(R.DrawingGroup, [container(R.DrawingGroupContainer, parts)]);
  }
}
