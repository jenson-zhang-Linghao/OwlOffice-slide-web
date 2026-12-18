import type { Frame, PathCommand, Point, ShapePath } from '../model';
import { binaryView } from './compound-file';
import type { PptRecord } from './ppt-records';

const verticesId = 0x145;
const segmentsId = 0x146;
const guidesId = 0x156;
const arrayProperties = new Set([0x145, 0x146, 0x151, 0x152, 0x155, 0x156, 0x157, 0x197]);

function arrayHeader(bytes: Uint8Array) {
  if (bytes.length < 6) return;
  const view = binaryView(bytes);
  const count = view.getUint16(0, true);
  const size = view.getUint16(4, true);
  const stride = size === 0xfff0 ? 4 : size;
  if (stride && count <= view.getUint16(2, true)) return { view, count, stride };
}

export function complexProperties(record: PptRecord | undefined) {
  const result = new Map<number, Uint8Array>();
  if (!record) return result;
  const view = binaryView(record.bytes);
  if (record.instance * 6 > view.byteLength) return result;
  let offset = record.instance * 6;
  for (let at = 0; at < record.instance * 6; at += 6) {
    const flags = view.getUint16(at, true);
    if (!(flags & 0x8000)) continue;
    const id = flags & 0x3fff;
    const size = view.getUint32(at + 2, true);
    const array = arrayProperties.has(id) ? arrayHeader(record.bytes.subarray(offset)) : undefined;
    // Some producers exclude the six-byte IMsoArray header from the declared length.
    const bytes = array && size === array.count * array.stride ? size + 6 : size;
    if (offset + bytes > view.byteLength) break;
    result.set(id, record.bytes.subarray(offset, offset + bytes));
    offset += bytes;
  }
  return result;
}

export function readArray(bytes: Uint8Array | undefined, sizes: number[]) {
  const header = bytes && arrayHeader(bytes);
  if (!header || !sizes.includes(header.stride) || 6 + header.count * header.stride > header.view.byteLength) return;
  return header;
}

const officeAngle = Math.PI / (180 * 65536);

function readGuides(bytes: Uint8Array | undefined, property: (id: number) => number | undefined, frame: Frame) {
  const guides = readArray(bytes, [8]);
  if (!guides) return [];
  const values: number[] = [];
  const width = (property(0x142) ?? 21600) - (property(0x140) ?? 0);
  const height = (property(0x143) ?? 21600) - (property(0x141) ?? 0);
  const base = new Map([[0x140, width / 2], [0x141, height / 2], [0x142, width], [0x143, height],
    [0x04f8, frame.width], [0x04f9, frame.height], [0x04fc, frame.width * 9525], [0x04fd, frame.height * 9525],
    [0x04fe, frame.width * 9525 / 2], [0x04ff, frame.height * 9525 / 2]]);
  const resolve = (id: number) => {
    if (id >= 0x400 && id <= 0x47f) return values[id - 0x400] ?? NaN;
    if (id >= 0x147 && id <= 0x14e || id === 0x153 || id === 0x154) return (property(id) ?? 0) | 0;
    return base.get(id) ?? NaN;
  };
  for (let index = 0; index < guides.count; index++) {
    const offset = 6 + index * 8;
    const kind = guides.view.getUint16(offset, true);
    const [x, y, z] = [0, 1, 2].map((key) => {
      const value = guides.view.getUint16(offset + 2 + key * 2, true);
      return kind & (0x2000 << key) ? resolve(value) : value;
    });
    let value = NaN;
    switch (kind & 0x1fff) {
      case 0: value = x + y - z; break;
      case 1: value = x * y / z; break;
      case 2: value = (x + y) / 2; break;
      case 3: value = Math.abs(x); break;
      case 4: value = Math.min(x, y); break;
      case 5: value = Math.max(x, y); break;
      case 6: value = Number.isFinite(x) ? x > 0 ? y : z : NaN; break;
      case 7: value = Math.hypot(x, y, z); break;
      case 8: value = Math.atan2(y, x) / officeAngle; break;
      case 9: value = x * Math.sin(y * officeAngle); break;
      case 10: value = x * Math.cos(y * officeAngle); break;
      case 11: value = x * Math.cos(Math.atan2(z, y)); break;
      case 12: value = x * Math.sin(Math.atan2(z, y)); break;
      case 13: value = Math.sqrt(x); break;
      case 14: value = x + (y + z) * 65536; break;
      case 15: value = z * Math.sqrt(1 - (x / y) ** 2); break;
      case 16: value = x * Math.tan(y * officeAngle); break;
    }
    values.push(Number.isFinite(value) ? value : NaN);
  }
  return values;
}

function readVertices(bytes: Uint8Array, guides: number[]) {
  const array = readArray(bytes, [4, 8]);
  if (!array) return [];
  const valueOf = (raw: number) => raw >= 0x80000000 && raw < 0x80000080 ? guides[raw - 0x80000000] ?? NaN : raw | 0;
  return Array.from({ length: array.count }, (_, index): Point => {
    const offset = 6 + index * array.stride;
    return array.stride === 4 ? [array.view.getInt16(offset, true), array.view.getInt16(offset + 2, true)]
      : [valueOf(array.view.getUint32(offset, true)), valueOf(array.view.getUint32(offset + 4, true))];
  });
}

function readSegments(bytes: Uint8Array | undefined, points: Point[], mode: number) {
  const segments = readArray(bytes, [2]);
  if (!segments) {
    if (bytes || mode < 0 || mode > 3) return { paths: [], incomplete: true };
    const commands: PathCommand[] = [{ kind: 'move', point: points[0] }];
    const curved = mode >= 2;
    if (curved && (points.length - 1) % 3) return { paths: [], incomplete: true };
    for (let i = 1; i < points.length; i += curved ? 3 : 1) {
      commands.push(curved ? { kind: 'cubic', first: points[i], second: points[i + 1], point: points[i + 2] }
        : { kind: 'line', point: points[i] });
    }
    const closed = mode === 1 || mode === 3;
    if (closed) commands.push({ kind: 'close' });
    return { paths: [{ commands, fill: closed, stroke: true }], incomplete: false };
  }
  const paths: ShapePath[] = [];
  let part: ShapePath = { commands: [], fill: true, stroke: true };
  let cursor = 0;
  let invalidPart = false;
  let incomplete = false;
  let active = false;
  const finish = () => {
    if (invalidPart) incomplete = true;
    else if (part.commands.length >= 2) paths.push(part);
    part = { commands: [], fill: true, stroke: true };
    invalidPart = active = false;
  };
  for (let i = 0; i < segments.count; i++) {
    const value = segments.view.getUint16(6 + 2 * i, true);
    const kind = value >>> 13;
    const count = value & 0x1fff;
    if (kind === 4) { finish(); continue; }
    if (kind === 3) {
      if (active) part.commands.push({ kind: 'close' });
      else invalidPart = true;
      continue;
    }
    if (kind >= 5) {
      const escape = (value >>> 8) & 31;
      if (kind === 5 && escape === 10 && !(value & 255)) part.fill = false;
      else if (kind === 5 && escape === 11 && !(value & 255)) part.stroke = false;
      else { cursor += value & 255; invalidPart = true; }
      continue;
    }
    const size = kind === 2 ? 1 : count * (kind === 1 ? 3 : 1);
    if (cursor + size > points.length) { invalidPart = true; break; }
    if (kind === 2) {
      part.commands.push({ kind: 'move', point: points[cursor] });
      active = true;
    } else if (!active) invalidPart = true;
    else if (kind === 1) {
      for (let j = cursor; j < cursor + size; j += 3) {
        part.commands.push({ kind: 'cubic', first: points[j], second: points[j + 1], point: points[j + 2] });
      }
    } else for (let j = cursor; j < cursor + size; j++) part.commands.push({ kind: 'line', point: points[j] });
    cursor += size;
  }
  finish();
  return { paths, incomplete: incomplete || cursor !== points.length };
}

// Some PPT exporters write newer DrawingML presets as guided polygons with
// zero coordinate extents and saturated guide constants. Recover only broken
// contours whose vertex, connection-site and adjustment counts agree.
function recoverPreset(complex: Map<number, Uint8Array>, points: Point[], paths: ShapePath[], adj?: number) {
  const guides = readArray(complex.get(guidesId), [8]);
  if (!guides) return;
  let saturated = false;
  for (let i = 0; i < guides.count; i++) {
    const at = 6 + i * 8;
    if ([2, 4, 6].some(n => guides.view.getUint16(at + n, true) === 32767)) { saturated = true; break; }
  }
  if (!saturated) return;
  const sites = readArray(complex.get(0x151), [8])?.count;
  const commands = paths[0]?.commands;
  if (!sites || !commands || paths.length !== 1 || adj === undefined ||
    commands.some(c => c.kind !== 'line' && c.kind !== 'move' && c.kind !== 'close')) return;
  const n = points.length;
  if (n === 8 && sites === 4 && commands.length === 10 && commands[4].kind === 'close' &&
    commands[9].kind === 'close' && adj > 0 && adj < 50000) {
    const [a, b, c, d, e, f, g, h] = points;
    if (a[0] === d[0] && b[0] === c[0] && a[1] === b[1] && c[1] === d[1] &&
      e[0] === f[0] && g[0] === h[0] && e[1] === h[1] && f[1] === g[1] && e[0] > g[0]) return 'frame';
  }
  if (commands.length !== n + 1 || commands.at(-1)?.kind !== 'close') return;
  const collapsed = new Set(points.map(([x, y]) => x + ',' + y)).size < n;
  if (!collapsed && !points.some(([x, y]) => x < -1 || y < -1)) return;
  if (sites * 2 === n && [6, 10, 12].includes(sites) && adj > 0 && adj < 50000) return 'star' + sites;
  if (sites === n && adj > 100000) {
    if (n === 7) return 'heptagon';
    if (n === 10) return 'decagon';
  }
}

export function readLegacyGeometry(record: PptRecord | undefined, frame: Frame, property: (id: number) => number | undefined,
  type?: number): { paths: ShapePath[]; incomplete: boolean; recovered?: string } | undefined {
  const complex = complexProperties(record);
  const vertices = complex.get(verticesId);
  if (!vertices) return;
  const points = readVertices(vertices, readGuides(complex.get(guidesId), property, frame));
  if (points.length < 2 || points.some(([x, y]) => !Number.isFinite(x) || !Number.isFinite(y))) return { paths: [], incomplete: true };
  const left = (property(0x140) ?? 0) | 0;
  const top = (property(0x141) ?? 0) | 0;
  const right = (property(0x142) ?? 21600) | 0;
  const bottom = (property(0x143) ?? 21600) | 0;
  const width = right > left ? right - left : points.reduce((max, [x]) => Math.max(max, x), left) - left;
  const height = bottom > top ? bottom - top : points.reduce((max, [, y]) => Math.max(max, y), top) - top;
  const normalized = points.map(([x, y]): Point => [width > 0 ? (x - left) * frame.width / width : 0,
    height > 0 ? (y - top) * frame.height / height : 0]);
  const result = readSegments(complex.get(segmentsId), normalized, property(0x144) ?? 4);
  if (type === 0xfff && !result.incomplete && !left && !top && !right && !bottom && complex.has(guidesId)) {
    const recovered = recoverPreset(complex, points, result.paths, property(0x147));
    if (recovered) return { ...result, recovered };
  }
  return result;
}
