// From OwlOffice Word (MIT). See public/owloffice-word-metafile-license.txt.
import { escapeXml } from "./XmlEscape";
import { readBrush, readPath, readPen, type EmfPath, type EmfPen } from "./EmfPlusObjects";
import { color, COMPRESSED, EmfRecord, formatNumbers, IDENTITY, multiply, rectangle, SOLID_COLOR, transform, type Matrix, type Rect } from "./EmfPlusRecords";

type Scene = { viewport: Rect; body: string[] };
type Clip = { rect?: Rect; path?: string; infinite?: boolean };
type EmfObject =
  | { kind: "brush"; paint: string }
  | { kind: "path"; path: EmfPath }
  | { kind: "pen"; pen: EmfPen }
  | { kind: "clip"; clip: Clip }
  | { kind: "image"; scene: Scene }
  | { kind: "font"; family: string; size: number; style: number };

const HEADER_BYTES = 88;
const EMF_COMMENT = 70;
const EMF_EOF = 14;
const EMF_SIGNATURE = 0x464d4520;
const EMF_PLUS_SIGNATURE = 0x2b464d45;
const MAX_DRAWING_BYTES = 20 * 1024 * 1024;

/** Plays the supported EMF+ drawing records into a self-contained SVG for the canvas image cache. */
export function readEmfPlusPreview(bytes: Uint8Array): { recognized: boolean; svg?: string } {
  const stream = new EmfRecord(bytes);
  let recognized = false;
  const definitions: string[] = [];
  let svg: string | undefined;
  try {
    const scene = readScene(stream, definitions, 0, () => { recognized = true; });
    if (scene) {
      const [, , width, height] = scene.viewport;
      const scale = Math.min(2, 1600 / Math.max(width, height));
      svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${Math.ceil(width * scale)}" height="${Math.ceil(height * scale)}" viewBox="${formatNumbers(scene.viewport)}">`
        + `<defs>${definitions.join("")}</defs>${scene.body.join("")}</svg>`;
    }
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
  }
  return { recognized, svg };
}

function readScene(data: EmfRecord, definitions: string[], depth: number, onRecognized: () => void): Scene | undefined {
  if (!data.has(0, HEADER_BYTES) || data.u32(0) !== 1 || data.u32(40) !== EMF_SIGNATURE) return undefined;
  const size = data.u32(48);
  if (size < HEADER_BYTES || size > data.size) return undefined;
  const bounds = (at: number, sx = 1, sy = 1): Rect => {
    const x = data.i32(at), y = data.i32(at + 4);
    return [x * sx, y * sy, (data.i32(at + 8) - x) * sx, (data.i32(at + 12) - y) * sy];
  };
  let viewport = bounds(8);
  if (depth > 0 && data.i32(80) > 0 && data.i32(84) > 0) {
    const frame = bounds(24, data.i32(72) / (100 * data.i32(80)), data.i32(76) / (100 * data.i32(84)));
    if (frame[2] > 0 && frame[3] > 0) viewport = frame;
  }
  const painter = new EmfPlusPlayback(viewport, definitions, depth);
  for (let at = 0; at + 8 <= size;) {
    const type = data.u32(at);
    const length = data.u32(at + 4);
    if (length < 8 || length % 4 || length > size - at) return undefined;
    if (type === EMF_COMMENT && length >= 16 && data.u32(at + 12) === EMF_PLUS_SIGNATURE) {
      onRecognized();
      if (size > MAX_DRAWING_BYTES || viewport[2] <= 0 || viewport[3] <= 0) return undefined;
      const commentSize = data.u32(at + 8);
      if (commentSize < 4 || commentSize > length - 12 || !painter.comment(data.subrecord(at + 16, commentSize - 4))) return undefined;
    } else if (type === EMF_EOF) {
      return painter.complete() ? { viewport, body: painter.body } : undefined;
    } else if (type !== EMF_COMMENT && painter.requiresGdi) {
      return undefined;
    }
    at += length;
  }
  return undefined;
}

class EmfPlusPlayback {
  readonly body: string[] = [];
  requiresGdi = false;
  private objects = new Map<number, EmfObject>();
  private world = IDENTITY;
  private pageScale = 1;
  private masks: string[] = [];
  private started = false;
  private finished = false;
  private outputLength = 0;

  constructor(private viewport: Rect, private definitions: string[], private depth: number) {}

  complete(): boolean { return this.started && this.finished && this.body.length > 0; }

  comment(stream: EmfRecord): boolean {
    for (let at = 0; at < stream.size;) {
      const length = stream.u32(at + 4);
      const dataSize = stream.u32(at + 8);
      if (length < 12 || length % 4 || !stream.has(at, length) || dataSize > length - 12) return false;
      this.requiresGdi = false;
      if (!this.record(stream.u16(at), stream.u16(at + 2), stream.subrecord(at + 12, dataSize))) return false;
      at += length;
    }
    return true;
  }

  private define = (content: (id: string) => string): string => {
    if (this.definitions.length >= 12000) throw new RangeError("Too many EMF+ definitions");
    const id = `emf${this.definitions.length}`;
    this.definitions.push(content(id));
    return id;
  };

  private get<K extends EmfObject["kind"]>(id: number, kind: K): Extract<EmfObject, { kind: K }> | undefined {
    const value = this.objects.get(id);
    return value?.kind === kind ? value as Extract<EmfObject, { kind: K }> : undefined;
  }

  private defineObject(flags: number, data: EmfRecord): boolean {
    if (flags & SOLID_COLOR) return false; // Continued objects require reassembly.
    let object: EmfObject | undefined;
    switch (flags >> 8) {
      case 1: {
        const paint = readBrush(data, this.define);
        if (paint) object = { kind: "brush", paint };
        break;
      }
      case 2: {
        const pen = readPen(data, this.define);
        if (pen) object = { kind: "pen", pen };
        break;
      }
      case 3: {
        const path = readPath(data);
        if (path) object = { kind: "path", path };
        break;
      }
      case 4: {
        const type = data.u32(8);
        if (type === 0x10000003 || type === 0x10000002) object = { kind: "clip", clip: { infinite: type === 0x10000003 } };
        if (type === 0x10000000) object = { kind: "clip", clip: { rect: data.rect(12) } };
        break;
      }
      case 5: {
        if (this.depth >= 3 || data.u32(4) !== 2) break;
        const scene = readScene(data.subrecord(16, data.u32(12)), this.definitions, this.depth + 1, () => {});
        if (scene) object = { kind: "image", scene };
        break;
      }
      case 6: {
        const count = data.u32(20);
        if (count > 256) break;
        object = { kind: "font", family: data.text(24, count).split("\0")[0], style: data.u32(12), size: data.number(4) };
        break;
      }
    }
    const id = flags & 0xff;
    if (object) this.objects.set(id, object);
    else this.objects.delete(id);
    return true;
  }

  private matrix(): string {
    const zoom = this.pageScale;
    return transform(multiply([zoom, 0, 0, zoom, 0, 0], this.world));
  }

  private paint(element: string): boolean {
    let xml = `<g transform="${this.matrix()}">${element}</g>`;
    for (const mask of this.masks) xml = `<g ${mask}>${xml}</g>`;
    this.outputLength += xml.length;
    if (this.outputLength > MAX_DRAWING_BYTES) return false;
    this.body.push(xml);
    return true;
  }

  private brush(flags: number, value: number): string | undefined {
    return flags & SOLID_COLOR ? color(value) : this.get(value, "brush")?.paint;
  }

  private clip(clip: Clip, mode: number): boolean {
    if (mode !== 0 && mode !== 1 && mode !== 4) return false;
    if (mode === 0) this.masks = [];
    if (clip.infinite && mode !== 4) return true;
    const tag = clip.path !== undefined ? `<path d="${clip.path}" clip-rule="evenodd" fill-rule="evenodd" transform="${this.matrix()}"/>`
      : clip.rect ? `<rect ${rectangle(clip.rect)} transform="${this.matrix()}"/>`
      : clip.infinite ? `<rect ${rectangle(this.viewport)}/>` : "";
    const id = mode === 4
      ? this.define((id) => `<mask id="${id}" maskUnits="userSpaceOnUse" ${rectangle(this.viewport)}><rect ${rectangle(this.viewport)} fill="white"/><g fill="black">${tag}</g></mask>`)
      : this.define((id) => `<clipPath id="${id}" clipPathUnits="userSpaceOnUse">${tag}</clipPath>`);
    this.masks.push(`${mode === 4 ? "mask" : "clip-path"}="url(#${id})"`);
    return this.masks.length <= 64;
  }

  private fillRects(flags: number, data: EmfRecord): boolean {
    const fill = this.brush(flags, data.u32(0));
    const count = data.u32(4);
    const compressed = (flags & COMPRESSED) !== 0;
    const stride = compressed ? 8 : 16;
    if (!fill || count > 50000 || !data.has(8, count * stride)) return false;
    return this.paint(Array.from({ length: count }, (_, i) =>
      `<rect ${rectangle(data.rect(8 + i * stride, compressed))} fill="${fill}"/>`).join(""));
  }

  private strokePath(path: EmfPath, pen: EmfPen): boolean {
    const cap = (at: EmfPath["start"], shape: EmfPen["start"], start: boolean) =>
      at && shape ? `<path d="${shape.path}" fill="${pen.paint}" transform="translate(${formatNumbers(at.point)}) rotate(${at.angle - 90 + (start ? 180 : 0)}) scale(${Math.max(1, pen.width) * shape.scale})"/>` : "";
    return this.paint(`<path d="${path.path}" fill="none" stroke="${pen.paint}" stroke-width="${pen.width}" ${pen.attrs}/>`
      + cap(path.start, pen.start, true) + cap(path.end, pen.end, false));
  }

  private drawText(flags: number, data: EmfRecord): boolean {
    const font = this.get(flags & 0xff, "font");
    const ink = this.brush(flags, data.u32(0));
    const options = data.u32(4);
    const transformed = data.u32(8) !== 0;
    const count = data.u32(12);
    if (!font || font.size <= 0 || !ink || !(options & 1) || (options & ~5) || count > 10000) return false;
    if (!count) return true;
    const positions = 16 + 2 * count;
    const realized = (options & 4) !== 0;
    const matrixAt = positions + 8 * (realized ? 1 : count);
    if (!data.has(16, matrixAt - 16 + (transformed ? 24 : 0))) return false;
    const text = data.text(16, count);
    const glyphMatrix = transformed ? transform(data.matrix(matrixAt)) : "";
    const family = escapeXml(font.family.replace(/["\\\u0000-\u001f]/g, ""));
    const attrs = `fill="${ink}" font-size="${font.size}" font-family="&quot;${family}&quot;, Microsoft YaHei, PingFang SC, Noto Sans CJK SC, sans-serif"`
      + (font.style & 1 ? ' font-weight="bold"' : "") + (font.style & 2 ? ' font-style="italic"' : "")
      + (font.style & 12 ? ` text-decoration="${[font.style & 4 ? "underline" : "", font.style & 8 ? "line-through" : ""].join(" ").trim()}"` : "");
    const draw = (value: string, index: number) => {
      const pos = formatNumbers(data.point(positions + 8 * index));
      const content = escapeXml(value.replace(/[\u0000-\u001f\ufffe\uffff]/g, ""));
      return `<text transform="translate(${pos}) ${glyphMatrix}" xml:space="preserve">${content}</text>`;
    };
    if (realized) return this.paint(`<g ${attrs}>${draw(text, 0)}</g>`);
    let index = 0;
    const glyphs = Array.from(text, (value) => {
      const glyph = draw(value, index);
      index += value.length;
      return glyph;
    });
    return this.paint(`<g ${attrs}>${glyphs.join("")}</g>`);
  }

  private drawImage(flags: number, data: EmfRecord): boolean {
    const scene = this.get(flags & 0xff, "image")?.scene;
    if (!scene || (flags & 0x0800) || data.u32(4) !== 2 || data.u32(24) !== 3) return false;
    const source = data.rect(8);
    const [, , width, height] = source;
    if (width <= 0 || height <= 0) return false;
    const compressed = (flags & COMPRESSED) !== 0;
    const stride = compressed ? 4 : 8;
    const [x, y] = data.point(28, compressed);
    const [x2, y2] = data.point(28 + stride, compressed);
    const [x3, y3] = data.point(28 + stride * 2, compressed);
    const place = transform([(x2 - x) / width, (y2 - y) / width, (x3 - x) / height, (y3 - y) / height, x, y]);
    return this.paint(`<g transform="${place}"><svg width="${width}" height="${height}" viewBox="${formatNumbers(source)}" preserveAspectRatio="none" overflow="hidden">${scene.body.join("")}</svg></g>`);
  }

  private record(type: number, flags: number, data: EmfRecord): boolean {
    const id = flags & 0xff;
    switch (type) {
      case 0x4001: this.started = data.has(0, 16); return this.started;
      case 0x4002: this.finished = true; return true;
      case 0x4004: this.requiresGdi = true; return true;
      case 0x4008: return this.defineObject(flags, data);
      case 0x4009:
        this.body.length = 0;
        this.body.push(`<rect ${rectangle(this.viewport)} fill="${color(data.u32(0))}"/>`);
        return true;
      case 0x400a: return this.fillRects(flags, data);
      case 0x4014: {
        const path = this.get(id, "path");
        const fill = this.brush(flags, data.u32(0));
        return !!path && !!fill && this.paint(`<path d="${path.path.path}" fill="${fill}" fill-rule="evenodd"/>`);
      }
      case 0x4015: {
        const path = this.get(id, "path");
        const pen = this.get(data.u32(0), "pen");
        return !!path && !!pen && this.strokePath(path.path, pen.pen);
      }
      case 0x401b: return this.drawImage(flags, data);
      case 0x401d: // SetRenderingOrigin.
      case 0x401e: // SetAntiAliasMode.
      case 0x401f: // SetTextRenderingHint.
        return true;
      case 0x402a: this.world = data.matrix(0); return true;
      case 0x402b: this.world = IDENTITY; return true;
      case 0x402c:
      case 0x402d:
      case 0x402e: {
        const change: Matrix = type === 0x402c ? data.matrix(0) : type === 0x402d
          ? [1, 0, 0, 1, data.number(0), data.number(4)]
          : [data.number(0), 0, 0, data.number(4), 0, 0];
        this.world = flags & 0x2000 ? multiply(change, this.world) : multiply(this.world, change);
        return true;
      }
      case 0x4030:
        this.pageScale = data.number(0);
        return id <= 2 && this.pageScale > 0;
      case 0x4031: this.masks = []; return true;
      case 0x4032: return this.clip({ rect: data.rect(0) }, (flags >> 8) & 0xf);
      case 0x4033: {
        const path = this.get(id, "path");
        return !!path && this.clip({ path: path.path.path }, (flags >> 8) & 0xf);
      }
      case 0x4034: {
        const region = this.get(id, "clip");
        return !!region && this.clip(region.clip, (flags >> 8) & 0xf);
      }
      case 0x4036: return this.drawText(flags, data);
      default: return false;
    }
  }
}
