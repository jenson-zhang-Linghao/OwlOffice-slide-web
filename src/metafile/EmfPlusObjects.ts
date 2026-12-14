// From OwlOffice Word (MIT). See public/owloffice-word-metafile-license.txt.
import { color, COMPRESSED, EmfRecord, formatNumbers, transform, type Point, type Rect } from "./EmfPlusRecords";

export interface EmfPath {
  path: string;
  bounds: Rect;
  start?: { point: Point; angle: number };
  end?: { point: Point; angle: number };
}

function boundsOf(points: Point[]): Rect {
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity;
  for (const [x, y] of points) {
    left = Math.min(left, x);
    top = Math.min(top, y);
    right = Math.max(right, x);
    bottom = Math.max(bottom, y);
  }
  return points.length ? [left, top, right - left, bottom - top] : [0, 0, 0, 0];
}

export function readPath(data: EmfRecord): EmfPath | undefined {
  const flags = data.u32(8);
  const count = data.u32(4);
  const compressed = (flags & COMPRESSED) !== 0;
  const stride = compressed ? 4 : 8;
  if ((flags & 0x1800) || count > 100000 || !data.has(12, count * (stride + 1))) return undefined;
  const points = Array.from({ length: count }, (_, i) => data.point(12 + i * stride, compressed));
  const types = 12 + count * stride;
  const commands: string[] = [];
  for (let i = 0; i < count; i++) {
    switch (data.u8(types + i) & 7) {
      case 0: commands.push("M" + formatNumbers(points[i])); break;
      case 1: commands.push("L" + formatNumbers(points[i])); break;
      case 3:
        if (i + 2 >= count) return undefined;
        commands.push("C" + formatNumbers([...points[i], ...points[i + 1], ...points[i + 2]]));
        i += 2;
        break;
      default: return undefined;
    }
    if (data.u8(types + i) & 0x80) commands.push("Z");
  }
  const tangent = (a: Point, b: Point) => Math.atan2(b[1] - a[1], b[0] - a[0]) * 180 / Math.PI;
  const start = points[0];
  const end = points[count - 1];
  return {
    path: commands.join(" "),
    bounds: boundsOf(points),
    start: count > 1 ? { point: start, angle: tangent(start, points[1]) } : undefined,
    end: count > 1 ? { point: end, angle: tangent(points[count - 2], end) } : undefined,
  };
}

export type AddDefinition = (definition: (id: string) => string) => string;

export function readBrush(data: EmfRecord, define: AddDefinition): string | undefined {
  const type = data.u32(4);
  if (type === 0) return color(data.u32(8));
  if (type !== 3 && type !== 4) return undefined;

  const flags = data.u32(8);
  const wrap = data.u32(12);
  let offset = 48;
  let geometry: string;
  let colors: [string, string];
  if (type === 4) {
    const [x, y, width] = data.rect(16);
    geometry = `x1="${x}" y1="${y}" x2="${x + width}" y2="${y}"`;
    colors = [color(data.u32(32)), color(data.u32(36))];
  } else {
    const count = data.u32(28);
    if (!count || !data.has(32, 4 * count + 4)) return undefined;
    offset = 32 + count * 4;
    const size = data.u32(offset);
    offset += 4;
    let bounds: Rect;
    if (flags & 1) {
      const boundary = readPath(data.subrecord(offset, size));
      if (!boundary) return undefined;
      bounds = boundary.bounds;
      offset += size;
    } else {
      if (size > 100000 || !data.has(offset, 8 * size)) return undefined;
      bounds = boundsOf(Array.from({ length: size }, (_, i) => data.point(offset + 8 * i)));
      offset += size * 8;
    }
    const radius = Math.max(bounds[2], bounds[3]) / 2;
    if (radius <= 0) return color(data.u32(16));
    const [x, y] = data.point(20);
    geometry = `cx="${x}" cy="${y}" r="${radius}"`;
    colors = [color(data.u32(16)), color(data.u32(32))];
  }

  const matrix = flags & 2 ? ` gradientTransform="${transform(data.matrix(offset))}"` : "";
  if (flags & 2) offset += 24;
  let stops = colors.map((colorValue, index) => `<stop offset="${index}" stop-color="${colorValue}"/>`);
  if (flags & 4) {
    const count = data.u32(offset);
    offset += 4;
    if (count > 1024 || !data.has(offset, 8 * count)) return undefined;
    if (count) stops = Array.from({ length: count }, (_, i) => {
      const position = Math.max(0, Math.min(1, data.number(offset + i * 4)));
      return `<stop offset="${position}" stop-color="${color(data.u32(offset + (count + i) * 4))}"/>`;
    });
  }
  const tag = type === 4 ? "linearGradient" : "radialGradient";
  const spread = wrap === 4 ? "pad" : wrap === 0 ? "repeat" : "reflect";
  const id = define((id) => `<${tag} id="${id}" gradientUnits="userSpaceOnUse" spreadMethod="${spread}" ${geometry}${matrix}>${stops.join("")}</${tag}>`);
  return `url(#${id})`;
}

interface LineCap { path: string; scale: number }
export interface EmfPen { paint: string; width: number; attrs: string; start?: LineCap; end?: LineCap }

export function readPen(data: EmfRecord, define: AddDefinition): EmfPen | undefined {
  const flags = data.u32(8);
  if (flags & ~0x19ff) return undefined;
  const width = Math.max(0.01, data.number(16));
  let offset = flags & 1 ? 44 : 20;
  let cap = "butt", join = "miter", miter = 10, dashOffset = 0;
  let dashes: number[] = [];
  for (let bit = 2; bit <= 0x80; bit <<= 1) {
    if (!(flags & bit)) continue;
    const value = data.u32(offset);
    switch (bit) {
      case 2: cap = value === 2 ? "round" : value === 1 ? "square" : "butt"; break;
      case 8: join = value === 2 ? "round" : value === 1 ? "bevel" : "miter"; break;
      case 0x10: miter = Math.max(1, data.number(offset)); break;
      case 0x20: dashes = [[], [4, 2], [1, 2], [4, 2, 1, 2], [4, 2, 1, 2, 1, 2]][value] ?? []; break;
      case 0x80: dashOffset = data.number(offset); break;
    }
    offset += 4;
  }
  if (flags & 0x100) {
    const count = data.u32(offset);
    offset += 4;
    if (count > 256 || !data.has(offset, 4 * count)) return undefined;
    dashes = Array.from({ length: count }, (_, i) => Math.max(0.01, data.number(offset + i * 4)));
    offset += 4 * count;
  }
  const nextCap = (): LineCap | undefined => {
    const size = data.u32(offset);
    const cap = data.subrecord(offset + 4, size);
    offset += 4 + size;
    if (cap.u32(4) !== 0 || cap.u32(8) !== 1) return undefined;
    const outline = readPath(cap.subrecord(60, cap.u32(56)));
    return outline && { path: outline.path, scale: cap.number(36) };
  };
  const start = flags & 0x800 ? nextCap() : undefined;
  const end = flags & 0x1000 ? nextCap() : undefined;
  if ((flags & 0x800 && !start) || (flags & 0x1000 && !end)) return undefined;
  const paint = readBrush(data.subrecord(offset), define);
  if (!paint) return undefined;
  const dash = dashes.length ? ` stroke-dasharray="${formatNumbers(dashes.map((n) => n * width))}" stroke-dashoffset="${dashOffset * width}"` : "";
  return { paint, width, attrs: `stroke-linecap="${cap}" stroke-linejoin="${join}" stroke-miterlimit="${miter}"${dash}`, start, end };
}
