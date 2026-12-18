import { decodeImage } from '../image';
import type { Fill, Frame, ImageFill, LineEnd, Shape, SlideObject, TextBody } from '../model';
import { binaryView } from './compound-file';
import { complexProperties, readArray, readLegacyGeometry } from './ppt-geometry';
import { field, masterToPx, RecordType, recordAt, records, type PptRecord } from './ppt-records';
import { externalId, type chartReader } from './ppt-chart';
import { readTableGroup } from './ppt-table';
import { maskedSource } from './ppt-picture';
import { readLayout, shapeTextTags, tagData } from './ppt-text-tags';
import { legacyText, paragraphsOf, type LegacyText, type TextContext } from './ppt-text';

export const Property = {
  groupFlags: 0x3bf, rotation: 4, textLeft: 0x81, textTop: 0x82, textRight: 0x83, textBottom: 0x84, textWrap: 0x85,
  textAnchor: 0x87, textFlow: 0x88, cropTop: 0x100, cropBottom: 0x101, cropLeft: 0x102, cropRight: 0x103, image: 0x104,
  geoLeft: 0x140, geoTop: 0x141, geoRight: 0x142, geoBottom: 0x143,
  adjust1: 0x147, adjust2: 0x148, adjust3: 0x149,
  fillType: 0x180, fillColor: 0x181, fillOpacity: 0x182, fillBackColor: 0x183, fillBackOpacity: 0x184,
  fillImage: 0x186, gradientAngle: 0x18b, gradientFocus: 0x18c, fillShadeColors: 0x197, fillFlags: 0x1bf, lineColor: 0x1c0, lineOpacity: 0x1c1,
  lineWidth: 0x1cb, lineDash: 0x1ce, startArrow: 0x1d0, endArrow: 0x1d1, startWidth: 0x1d2, startLength: 0x1d3,
  endWidth: 0x1d4, endLength: 0x1d5, lineFlags: 0x1ff, masterShape: 0x301,
} as const;

export const cropKeys = [Property.cropLeft, Property.cropTop, Property.cropRight, Property.cropBottom] as const;

const ShapeFlag = { patriarch: 4, deleted: 8, ole: 16, flipX: 64, flipY: 128, background: 1024 };
export const geometry = new Map([[0, 'rect'], [1, 'rect'], [2, 'roundRect'], [3, 'ellipse'], [4, 'diamond'],
  [5, 'triangle'], [6, 'rtTriangle'], [7, 'parallelogram'], [8, 'trapezoid'], [9, 'hexagon'], [10, 'octagon'],
  [11, 'plus'], [12, 'star5'], [13, 'rightArrow'], [15, 'homePlate'], [18, 'star16'], [20, 'line'], [23, 'donut'],
  [32, 'straightConnector1'], [33, 'bentConnector2'],
  [34, 'bentConnector3'], [35, 'bentConnector4'], [36, 'bentConnector5'], [37, 'curvedConnector2'],
  [38, 'curvedConnector3'], [39, 'curvedConnector4'], [40, 'curvedConnector5'], [55, 'chevron'],
  [56, 'pentagon'], [57, 'noSmoking'], [58, 'star8'], [60, 'star32'], [66, 'leftArrow'],
  [67, 'downArrow'], [68, 'upArrow'], [69, 'leftRightArrow'], [70, 'upDownArrow'],
  [73, 'lightningBolt'], [74, 'heart'], [92, 'star24'],
  [109, 'flowChartProcess'], [110, 'flowChartDecision'], [111, 'flowChartInputOutput'],
  [112, 'flowChartPredefinedProcess'], [113, 'flowChartInternalStorage'], [114, 'flowChartDocument'],
  [116, 'flowChartTerminator'], [117, 'flowChartPreparation'], [118, 'flowChartManualInput'], [120, 'flowChartConnector'],
  [125, 'flowChartCollate'], [126, 'flowChartSort'], [127, 'flowChartExtract'], [128, 'flowChartMerge'],
  [177, 'flowChartOffpageConnector'], [183, 'sun'], [184, 'moon'], [187, 'star4'], [202, 'rect']]);
const lineEnds = new Map<number, LineEnd['type']>([[1, 'triangle'], [2, 'stealth'], [3, 'diamond'], [4, 'oval'], [5, 'arrow']]);
const bitmapTypes = new Map([[0xf01d, 'image/jpeg'], [0xf01e, 'image/png'], [0xf02a, 'image/jpeg']]);
const twoImageIds = new Set([0x46b, 0x6e1, 0x6e3]);
const signed = (value: number) => value | 0;
const alpha = (value: number) => Math.min(1, Math.max(0, value / 65536));

export function rgb(value: number, opacity = 1) {
  return `rgba(${value & 255},${value >>> 8 & 255},${value >>> 16 & 255},${opacity})`;
}

function shapeColor(value: number | undefined, colors: string[], opacity: number) {
  if (value === undefined) return;
  const flags = value >>> 24;
  if (flags & 8) {
    const color = colors[value & 255];
    return color && opacity < 1 ? color.replace(/,1\)$/, `,${opacity})`) : color;
  }
  if (flags === 0 || flags === 4) return rgb(value, opacity);
}

function options(parent: PptRecord | undefined) {
  const result = new Map<number, number>();
  if (!parent) return result;
  const view = binaryView(parent.bytes);
  const count = Math.min(parent.instance, Math.floor(view.byteLength / 6));
  for (let index = 0; index < count; index++) {
    const entry = view.getUint16(index * 6, true);
    if (!(entry & 0x8000)) result.set(entry & 0x3fff, view.getUint32(index * 6 + 2, true));
  }
  return result;
}

interface ShapeData {
  children: PptRecord[];
  type: number;
  flags: number;
  id?: number;
  properties: Map<number, number>;
  propertyTable?: PptRecord;
  isPlaceholder: boolean;
}

function layerState(shape: ShapeData) {
  const tag = tagData(shape.children.find(r => r.type === RecordType.ClientData), 'OWLOFFICE_LAYER_1');
  const state: Pick<SlideObject, 'hidden' | 'locked' | 'layerName'> = {};
  const flags = shape.properties.get(Property.groupFlags) ?? 0;
  if ((flags & 0x20002) === 0x20002) state.hidden = true;
  if (tag && tag.bytes.length <= 1025) {
    if (tag.bytes[0] === 1) state.locked = true;
    if (tag.bytes.length > 1) state.layerName = new TextDecoder().decode(tag.bytes.subarray(1));
  }
  return state;
}

export function shapeData(parent: PptRecord): ShapeData {
  const children = records(parent);
  const shape = children.find((child) => child.type === RecordType.Shape);
  const propertyTable = children.find((child) => child.type === RecordType.ShapeProperties);
  return { children, type: shape?.instance ?? 0, flags: field(shape, 4) ?? 0, id: field(shape, 0),
    properties: options(propertyTable), propertyTable,
    isPlaceholder: records(children.find((child) => child.type === RecordType.ClientData))
      .some((child) => child.type === RecordType.Placeholder) };
}

function rect(record: PptRecord, topFirst: boolean) {
  const view = binaryView(record.bytes);
  const at = (index: number) => view.byteLength === 8 ? view.getInt16(index * 2, true) : view.getInt32(index * 4, true);
  const x = at(topFirst ? 1 : 0);
  const y = at(topFirst ? 0 : 1);
  return { x: masterToPx(x), y: masterToPx(y), width: masterToPx(at(2) - x), height: masterToPx(at(3) - y) };
}

function frame(data: ShapeData, fallback: ShapeData | undefined, property: (key: number) => number | undefined): Frame | undefined {
  const client = data.children.find((child) => child.type === RecordType.ClientAnchor);
  const child = data.children.find((record) => record.type === RecordType.ChildAnchor);
  const masterAnchor = fallback?.children.find((record) => record.type === RecordType.ClientAnchor);
  const source = client ?? child ?? masterAnchor;
  if (!source || (source.bytes.length !== 8 && source.bytes.length !== 16)) return;
  const bounds = rect(source, source.type === RecordType.ClientAnchor);
  if (bounds.width < 0 || bounds.height < 0) return;
  return { ...bounds, rotation: signed(property(Property.rotation) ?? 0) * Math.PI / (180 * 65536),
    flipX: Boolean(data.flags & ShapeFlag.flipX), flipY: Boolean(data.flags & ShapeFlag.flipY) };
}

export function drawingRecords(atoms: PptRecord[]) {
  const drawing = atoms.find((atom) => atom.type === RecordType.Drawing);
  return records(records(drawing).find((atom) => atom.type === RecordType.DrawingContainer));
}

export function masterShapes(children: PptRecord[], result = new Map<number, ShapeData>(), depth = 0) {
  if (depth > 64) return result;
  for (const child of children) {
    if (child.type === RecordType.ShapeContainer) {
      const shape = shapeData(child);
      if (shape.id !== undefined) result.set(shape.id, shape);
    }
    if (child.type === RecordType.ShapeGroup) masterShapes(records(child), result, depth + 1);
  }
  return result;
}

export class LegacyImages {
  private readonly entries: PptRecord[];
  private readonly cached = new Map<number, Promise<HTMLImageElement | undefined>>();
  readonly defaults: Map<number, number>;

  constructor(atoms: PptRecord[], private readonly pictureStream: Uint8Array | undefined) {
    const drawingGroup = records(atoms.find((atom) => atom.type === RecordType.DrawingGroup));
    const entries = records(drawingGroup.find((atom) => atom.type === RecordType.DrawingGroupContainer));
    this.entries = records(entries.find((atom) => atom.type === RecordType.BlipStore));
    this.defaults = options(entries.find((atom) => atom.type === RecordType.ShapeProperties));
  }

  imageUid(index: number) {
    return this.entries[index - 1]?.bytes.subarray(2, 18);
  }

  get(index: number) {
    if (!this.cached.has(index)) this.cached.set(index, this.read(index));
    return this.cached.get(index)!;
  }

  // Inspect the stored record without decoding or allocating a bitmap.
  blip(index: number) {
    const entry = this.entries[index - 1];
    if (entry?.type !== RecordType.BlipStoreEntry || entry.bytes.length < 36) return;
    const position = 36 + entry.bytes[33];
    if (position > entry.bytes.length) return;
    return position < entry.bytes.length ? recordAt(entry.bytes, position)
      : this.pictureStream && recordAt(this.pictureStream, field(entry, 28)!);
  }

  private async read(index: number) {
    try {
      const blip = this.blip(index);
      if (!blip) return;
      if (blip.type === 0xf01a || blip.type === 0xf01b) {
        const { readMetafileBlip } = await import('../metafile');
        const emf = blip.type === 0xf01a;
        return readMetafileBlip(blip.bytes, emf ? 'emf' : 'wmf', blip.instance === (emf ? 0x3d5 : 0x217));
      }
      const type = bitmapTypes.get(blip.type);
      const content = blip.bytes.subarray(twoImageIds.has(blip.instance) ? 33 : 17);
      if (type && content.length) return decodeImage(Uint8Array.from(content), type);
    } catch (error) {
      if (!(error instanceof RangeError)) throw error;
    }
  }
}

export interface DrawingContext extends TextContext {
  onApproximation: () => void;
  images: LegacyImages;
  readChart?: ReturnType<typeof chartReader>;
  outlines: LegacyText[];
  matchedOutlines: Set<number>;
  master: ReturnType<typeof masterShapes>;
  title?: string;
}

function flagged(local: number | undefined, fallback: number | undefined, global: number | undefined, bit: number, defaultValue: boolean) {
  const mask = 1 << bit;
  const entry = [local, fallback, global].find((value) => value !== undefined && (value >>> 16 & mask) !== 0);
  return entry === undefined ? defaultValue : Boolean(entry & mask);
}

export const imageIndices = new WeakMap<HTMLImageElement, number>();

async function imageFill(index: number, images: LegacyImages, property: (key: number) => number | undefined): Promise<ImageFill | undefined> {
  const image = await images.get(index);
  if (!image) return;
  imageIndices.set(image, index);
  const crop = (key: number) => signed(property(key) ?? 0) / 65536;
  return { kind: 'image', image, crop: [crop(Property.cropLeft), crop(Property.cropTop), crop(Property.cropRight), crop(Property.cropBottom)],
    inset: [0, 0, 0, 0] };
}

export function getText(data: ShapeData, ctx: Pick<DrawingContext, 'outlines' | 'matchedOutlines' | 'onUnsupported'>) {
  const textbox = records(data.children.find((child) => child.type === RecordType.ClientTextbox));
  const outline = field(textbox.find((record) => record.type === RecordType.OutlineTextRef), 0);
  const tags = shapeTextTags(data.children.find(item => item.type === RecordType.ClientData));
  const text = outline === undefined ? legacyText(textbox) : ctx.outlines[outline];
  if (!text) { ctx.onUnsupported(); return; }
  if (outline !== undefined) ctx.matchedOutlines.add(outline);
  return { ...text, extra: tags.extra, style9: text.style9 ?? tags.style9,
    layout: readLayout(tags.layoutData, text.value, text.style) };
}

export function textDirection(flow?: number): TextBody['direction'] {
  return flow === 1 ? 'eaVert' : flow === 2 ? 'vert270' : flow === 3 || flow === 5 ? 'vert' : undefined;
}

function readTextBody(source: LegacyText | undefined, property: (key: number) => number | undefined, ctx: DrawingContext): TextBody | undefined {
  if (!source?.value && !source?.style) return;
  const inset = (key: number, defaultValue: number) => property(key) === undefined ? defaultValue : signed(property(key)!) / 9525;
  const anchor = property(Property.textAnchor) ?? 0;
  return { ...source.layout?.body, direction: textDirection(property(Property.textFlow)),
    paragraphs: paragraphsOf(source, ctx), wrap: property(Property.textWrap) !== 2,
    anchor: anchor === 1 || anchor === 4 ? 'ctr' : anchor === 2 || anchor === 5 ? 'b' : 't',
    padding: [inset(Property.textTop, 4.8), inset(Property.textRight, 9.6), inset(Property.textBottom, 4.8), inset(Property.textLeft, 9.6)] };
}

export function gradientStops(data: ShapeData, fallback: ShapeData | undefined, colors: string[], front: number, back: number) {
  const stops = readArray(complexProperties(data.propertyTable).get(Property.fillShadeColors) ??
    complexProperties(fallback?.propertyTable).get(Property.fillShadeColors), [8]);
  if (!stops || stops.count < 2) return;
  const result: { offset: number; color: string }[] = [];
  for (let i = 0; i < stops.count; i++) {
    const at = 6 + i * 8;
    const offset = stops.view.getUint32(at + 4, true) / 65536;
    if (offset > 1 || offset < (result.at(-1)?.offset ?? 0)) return;
    const color = shapeColor(stops.view.getUint32(at, true), colors, front + (back - front) * offset);
    if (!color) return;
    result.push({ offset, color });
  }
  return result;
}

async function readFill(data: ShapeData, fallback: ShapeData | undefined, property: (key: number) => number | undefined,
  ctx: DrawingContext): Promise<Fill | undefined> {
  const type = property(Property.fillType) ?? 0;
  const enabled = flagged(data.properties.get(Property.fillFlags), fallback?.properties.get(Property.fillFlags),
    ctx.images.defaults.get(Property.fillFlags), 4, data.type !== 202 && data.type !== 0);
  if (!enabled) return;
  const image = property(Property.fillImage);
  if (type === 3 && image) {
    const fill = await imageFill(image, ctx.images, property);
    if (fill) return { ...fill, opacity: alpha(property(Property.fillOpacity) ?? 65536) };
  }
  const color = shapeColor(property(Property.fillColor), ctx.colors, alpha(property(Property.fillOpacity) ?? 65536)) ?? ctx.colors[4];
  if ((type === 4 || type === 7) && color) {
    const back = shapeColor(property(Property.fillBackColor), ctx.colors, alpha(property(Property.fillBackOpacity) ?? 65536));
    const stops = gradientStops(data, fallback, ctx.colors, alpha(property(Property.fillOpacity) ?? 65536),
      alpha(property(Property.fillBackOpacity) ?? 65536));
    const angle = signed(property(Property.gradientAngle) ?? 0) / 65536;
    if (stops || back) return { kind: 'linear', angle: ((90 - angle) % 360 + 360) % 360 * Math.PI / 180,
      scaled: type === 7, stops: stops ?? [{ offset: 0, color: angle ? color : back! }, { offset: 1, color: angle ? back! : color }] };
  }
  if (type !== 0) ctx.onUnsupported();
  if (color) return { kind: 'solid', color };
}

function stroke(data: ShapeData, fallback: ShapeData | undefined, property: (key: number) => number | undefined,
  ctx: DrawingContext): Shape['stroke'] {
  const enabled = flagged(data.properties.get(Property.lineFlags), fallback?.properties.get(Property.lineFlags),
    ctx.images.defaults.get(Property.lineFlags), 3, data.type !== 202 && data.type !== 0);
  if (!enabled) return;
  const color = shapeColor(property(Property.lineColor), ctx.colors, alpha(property(Property.lineOpacity) ?? 65536)) ?? ctx.colors[1];
  const width = (property(Property.lineWidth) ?? 9525) / 9525;
  const dash = property(Property.lineDash);
  const end = (kind: number, length: number, breadth: number): LineEnd | undefined => {
    const type = lineEnds.get(property(kind) ?? 0);
    const size = (value: number | undefined) => value === 0 ? 2 : value === 2 ? 5 : 3;
    if (type) return { type, length: size(property(length)), width: size(property(breadth)) };
  };
  return color ? { color, width, dash: dash ? [width * 4, width * 3] : [], cap: 'butt',
    start: end(Property.startArrow, Property.startLength, Property.startWidth),
    end: end(Property.endArrow, Property.endLength, Property.endWidth) } : undefined;
}

function connectorAdjustments(type: string | undefined, property: (key: number) => number | undefined) {
  if (!type || !/^(?:bent|curved)Connector/.test(type)) return;
  const fraction = (key: number, first: number, last: number) => {
    const value = property(key);
    const min = signed(property(first) ?? 0);
    const max = signed(property(last) ?? 21600);
    return value === undefined || max <= min ? 50000 : (signed(value) - min) * 100000 / (max - min);
  };
  return { adj1: fraction(Property.adjust1, Property.geoLeft, Property.geoRight),
    adj2: fraction(Property.adjust2, Property.geoTop, Property.geoBottom),
    adj3: fraction(Property.adjust3, Property.geoLeft, Property.geoRight) };
}

export async function drawLegacyPage(entries: PptRecord[], ctx: DrawingContext, decorations = false, depth = 0) {
  const objects: SlideObject[] = [];
  const origin = (entry: PptRecord) => decorations ? undefined : { path: String(entry.bytes.byteOffset) };
  let background: Fill | undefined;
  if (depth > 64) { ctx.onUnsupported(); return { objects, background }; }
  for (const entry of entries) {
    if (entry.type === RecordType.ShapeGroup) {
      const [head, ...groupChildren] = records(entry);
      if (!head || head.type !== RecordType.ShapeContainer) { ctx.onUnsupported(); continue; }
      const group = shapeData(head);
      const drawing = await drawLegacyPage(groupChildren, ctx, decorations, depth + 1);
      if (group.flags & ShapeFlag.patriarch) {
        objects.push(...drawing.objects);
        background ??= drawing.background;
      } else {
        const bounds = group.children.find((child) => child.type === RecordType.GroupBounds);
        const placement = frame(group, undefined, (id) => group.properties.get(id));
        if (bounds?.bytes.length === 16 && placement) {
          const object = { origin: origin(entry), kind: 'group' as const, frame: placement, childFrame: rect(bounds, false),
            ungroupable: drawing.objects.length === groupChildren.length, children: drawing.objects };
          const tertiary = group.children.find(child => child.type === RecordType.TertiaryProperties);
          const table = object.ungroupable && tertiary && readTableGroup(object, tertiary);
          objects.push({ ...(table || object), ...layerState(group) });
        } else ctx.onUnsupported();
      }
      continue;
    }
    if (entry.type !== RecordType.ShapeContainer) continue;
    const data = shapeData(entry);
    if (data.flags & ShapeFlag.deleted || (decorations && data.isPlaceholder)) continue;
    const reference = data.properties.get(Property.masterShape);
    const master = reference === undefined ? undefined : ctx.master.get(reference);
    const property = (id: number) => data.properties.get(id) ?? master?.properties.get(id) ?? ctx.images.defaults.get(id);
    if (data.flags & ShapeFlag.background) {
      background = await readFill(data, master, property, ctx);
      continue;
    }
    if (data.flags & ShapeFlag.ole) {
      const placement = frame(data, master, property);
      const id = externalId(data.children);
      const chart = id && placement && await ctx.readChart?.(id, placement);
      if (chart) {
        objects.push({ ...chart, ...layerState(data), origin: origin(entry) });
        continue;
      }
      const preview = property(Property.image);
      const fill = preview && await imageFill(preview, ctx.images, property);
      if (fill && placement) {
        objects.push({ kind: 'picture', frame: placement, fill,
          origin: decorations ? undefined : { path: String(entry.bytes.byteOffset), readOnly: true, noGroup: true } });
        ctx.onApproximation();
      } else ctx.onUnsupported();
      continue;
    }
    const source = getText(data, ctx);
    const placement = frame(data, master, property);
    if (!placement) { if (source?.value || data.flags & 512) ctx.onUnsupported(); continue; }
    if (!decorations && !ctx.title && (source?.kind === 0 || source?.kind === 6)) ctx.title = source.value.trim();
    const masked = source?.value ? undefined : maskedSource(data.children.find(c => c.type === RecordType.ClientData),
      property(Property.fillImage), id => ctx.images.imageUid(id));
    const picture = masked ?? property(Property.image);
    if (picture) {
      const fill = await imageFill(picture, ctx.images, property);
      const preset = geometry.get(data.type);
      if (fill) objects.push({ ...layerState(data), origin: origin(entry), kind: 'picture', frame: placement, fill,
        geometry: preset && preset !== 'rect' ? preset : undefined });
      else ctx.onUnsupported();
      continue;
    }
    const outline = readLegacyGeometry(data.propertyTable, placement, property, data.type);
    const preset = outline?.recovered ?? geometry.get(data.type);
    const paths = outline?.recovered ? undefined : outline?.paths;
    if (outline?.recovered) ctx.onApproximation();
    if (outline?.incomplete || (!preset && !paths?.length && !data.isPlaceholder)) ctx.onUnsupported();
    const text = readTextBody(source, property, ctx);
    const canDraw = outline && !outline.recovered ? Boolean(paths?.length) : Boolean(preset);
    if (!canDraw && !text) continue;
    const fill = canDraw ? await readFill(data, master, property, ctx) : undefined;
    objects.push({ ...layerState(data), origin: origin(entry), editableText: !decorations, kind: 'shape', frame: placement, geometry: preset ?? 'rect', fill, paths,
      adjustments: outline?.recovered && (preset === 'frame' || preset?.startsWith('star'))
        ? { adj: property(Property.adjust1)! } : connectorAdjustments(preset, property),
      stroke: canDraw ? stroke(data, master, property, ctx) : undefined, text });
  }
  return { objects, background };
}
