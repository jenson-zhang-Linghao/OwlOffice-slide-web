import type { Frame, PathCommand, Point, Shape, ShapePath } from './model';
import { attr, child, children, emu, number } from './ooxml';

const turn = 2 * Math.PI;
const drawingAngle = turn / 21600000;

function calculate(operator: string, [x, y, z]: number[]) {
  switch (operator) {
    case 'val': return x;
    case '+-': return x + y - z;
    case '+/': return (x + y) / z;
    case '*/': return x * y / z;
    case 'abs': return Math.abs(x);
    case 'at2': return Math.atan2(y, x) / drawingAngle;
    case 'cat2': return x * Math.cos(Math.atan2(z, y));
    case 'cos': return x * Math.cos(y * drawingAngle);
    case 'max': return Math.max(x, y);
    case 'min': return Math.min(x, y);
    case 'mod': return Math.hypot(x, y, z);
    case 'pin': return Math.min(z, Math.max(x, y));
    case 'sat2': return x * Math.sin(Math.atan2(z, y));
    case 'sin': return x * Math.sin(y * drawingAngle);
    case 'sqrt': return Math.sqrt(x);
    case 'tan': return x * Math.tan(y * drawingAngle);
    default: return NaN;
  }
}

function guideValues(geometry: Element, width: number, height: number) {
  const formulas = new Map<string, string>();
  for (const list of ['avLst', 'gdLst']) {
    for (const guide of children(child(geometry, list), 'gd')) {
      const name = attr(guide, 'name');
      const formula = attr(guide, 'fmla');
      if (name && formula) formulas.set(name, formula);
    }
  }
  const shorter = Math.min(width, height);
  const values = new Map(Object.entries({ l: 0, t: 0, r: width, b: height, w: width, h: height,
    hc: width / 2, vc: height / 2, ss: shorter, ls: Math.max(width, height) }));
  const visiting = new Set<string>();
  function resolve(token: string | undefined): number {
    if (token === undefined) return NaN;
    if (values.has(token)) return values.get(token)!;
    if (/^-?\d+$/.test(token)) return Number(token);
    const size = /^(wd|hd|ssd)(\d+)$/.exec(token);
    if (size) return (size[1] === 'wd' ? width : size[1] === 'hd' ? height : shorter) / Number(size[2]);
    const angle = /^(\d*)cd(\d+)$/.exec(token);
    if (angle) return 21600000 * Number(angle[1] || 1) / Number(angle[2]);
    const formula = formulas.get(token);
    if (!formula || visiting.has(token) || visiting.size >= 64) return NaN;
    visiting.add(token);
    const [operator, ...args] = formula.trim().split(/\s+/);
    let value: number;
    if (operator === '?:') {
      const condition = resolve(args[0]);
      value = Number.isFinite(condition) ? resolve(condition > 0 ? args[1] : args[2]) : NaN;
    } else value = calculate(operator, args.map(resolve));
    visiting.delete(token);
    values.set(token, Number.isFinite(value) ? value : NaN);
    return values.get(token)!;
  }
  return resolve;
}

type Resolve = ReturnType<typeof guideValues>;

// DrawingML supplies polar angles. Canvas uses the parameter of the ellipse.
function arcFrom(current: Point, rx: number, ry: number, angle: number, sweep: number) {
  const parameter = (theta: number) => Math.atan2(rx * Math.sin(theta), ry * Math.cos(theta));
  const start = parameter(angle);
  const next = parameter(angle + sweep);
  const clockwise = sweep >= 0;
  const distance = Math.abs(sweep) >= turn ? turn
    : ((clockwise ? next - start : start - next) + turn) % turn;
  const end = start + (clockwise ? distance : -distance);
  const center: Point = [current[0] - rx * Math.cos(start), current[1] - ry * Math.sin(start)];
  const point: Point = [center[0] + rx * Math.cos(end), center[1] + ry * Math.sin(end)];
  return { center, point, start, end };
}

function readPath(path: Element, frame: Frame, resolve: Resolve): ShapePath | undefined {
  const width = number(path, 'w');
  const height = number(path, 'h');
  const scaleX = width > 0 ? frame.width / width : emu(1);
  const scaleY = height > 0 ? frame.height / height : emu(1);
  const scale = ([x, y]: Point): Point => [x * scaleX, y * scaleY];
  let current: Point | undefined;
  let start: Point | undefined;
  const commands: PathCommand[] = [];
  for (const element of path.children) {
    const kind = element.localName;
    if (kind === 'close') {
      if (!start) return;
      commands.push({ kind: 'close' });
      current = start;
      continue;
    }
    if (kind === 'arcTo') {
      if (!current) return;
      const [rx, ry, angle, sweep] = ['wR', 'hR', 'stAng', 'swAng'].map((key) => resolve(attr(element, key)));
      if (![rx, ry, angle, sweep].every(Number.isFinite) || rx < 0 || ry < 0) return;
      if (!rx || !ry || !sweep) continue;
      const arc = arcFrom(current, rx, ry, angle * drawingAngle, sweep * drawingAngle);
      commands.push({ kind: 'arc', center: scale(arc.center), radii: scale([rx, ry]), start: arc.start, end: arc.end });
      current = arc.point;
      continue;
    }
    const points = children(element, 'pt').map((pt): Point => [resolve(attr(pt, 'x')), resolve(attr(pt, 'y'))]);
    if (!points.every((point) => point.every(Number.isFinite))) return;
    if (kind === 'moveTo' && points.length === 1) {
      current = start = points[0];
      commands.push({ kind: 'move', point: scale(current) });
    } else if (kind === 'lnTo' && current && points.length === 1) {
      current = points[0];
      commands.push({ kind: 'line', point: scale(current) });
    } else if (kind === 'quadBezTo' && current && points.length === 2) {
      current = points[1];
      commands.push({ kind: 'quad', control: scale(points[0]), point: scale(current) });
    } else if (kind === 'cubicBezTo' && current && points.length === 3) {
      current = points[2];
      commands.push({ kind: 'cubic', first: scale(points[0]), second: scale(points[1]), point: scale(current) });
    } else return;
  }
  if (commands.length < 2) return;
  return { commands, fill: attr(path, 'fill') !== 'none', stroke: !['0', 'false'].includes(attr(path, 'stroke') ?? '') };
}

export function readCustomGeometry(element: Element, frame: Frame) {
  const resolve = guideValues(element, frame.width * 9525, frame.height * 9525);
  const sources = children(child(element, 'pathLst'), 'path');
  const paths = sources.flatMap((node) => readPath(node, frame, resolve) ?? []);
  const hasShadedPath = sources.some((node) => !['norm', 'none'].includes(attr(node, 'fill') ?? 'norm'));
  const rect = child(element, 'rect');
  let textBounds: Shape['textBounds'];
  if (rect) {
    const [x, y, right, bottom] = ['l', 't', 'r', 'b'].map((side) => emu(resolve(attr(rect, side))));
    if ([x, y, right, bottom].every(Number.isFinite) && right > x && bottom > y) {
      textBounds = { x, y, width: right - x, height: bottom - y };
    }
  }
  return { paths, textBounds, incomplete: paths.length !== sources.length || !paths.length || hasShadedPath };
}
