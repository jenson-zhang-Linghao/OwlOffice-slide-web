import { extraPresets, tracePreset } from './preset-shapes';
import type { LineEnd, PathCommand, Point, Shape, Stroke } from './model';

const curvedConnectors = new Set(['curvedConnector2', 'curvedConnector3', 'curvedConnector4', 'curvedConnector5']);

export const supportedGeometry = new Set([
  'rect', 'roundRect', 'ellipse', 'triangle', 'diamond', 'hexagon', 'line', 'lineInv', 'straightConnector1',
  'bentConnector2', 'bentConnector3', 'bentConnector4', 'bentConnector5',
  ...curvedConnectors, ...extraPresets,
  'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'leftRightArrow', 'upDownArrow', 'chevron',
  'flowChartProcess', 'flowChartDecision', 'flowChartConnector', 'flowChartTerminator', 'flowChartInputOutput',
]);

function adjustment(shape: Shape, name: string, fallback = 0.5) {
  return shape.adjustments?.[name] === undefined ? fallback : shape.adjustments[name] / 100000;
}

function pin(value: number, max: number) {
  return Math.max(0, Math.min(max, value));
}

function arrowPoints(shape: Shape, width: number, height: number): Point[] {
  const vertical = shape.geometry === 'upArrow' || shape.geometry === 'downArrow' || shape.geometry === 'upDownArrow';
  const reverse = shape.geometry === 'leftArrow' || shape.geometry === 'upArrow';
  const doubleHead = shape.geometry === 'leftRightArrow' || shape.geometry === 'upDownArrow';
  const length = vertical ? height : width;
  const span = vertical ? width : height;
  const head = pin(Math.min(length, span) * adjustment(shape, 'adj2'), length / (doubleHead ? 2 : 1));
  const inset = span * (1 - pin(adjustment(shape, 'adj1'), 1)) / 2;
  const points: Point[] = [[doubleHead ? head : 0, inset], [length - head, inset], [length - head, 0],
    [length, span / 2], [length - head, span], [length - head, span - inset], [doubleHead ? head : 0, span - inset]];
  if (doubleHead) points.push([head, span], [0, span / 2], [head, 0]);
  return points.map(([along, across]) => {
    const position = reverse ? length - along : along;
    return vertical ? [across, position] : [position, across];
  });
}

function openPoints(shape: Shape, width: number, height: number): Point[] | undefined {
  const x = width * adjustment(shape, 'adj1');
  const y = height * adjustment(shape, 'adj2');
  const z = width * adjustment(shape, 'adj3');
  switch (shape.geometry) {
    case 'lineInv': return [[0, height], [width, 0]];
    case 'line':
    case 'straightConnector1': return [[0, 0], [width, height]];
    case 'bentConnector2': return [[0, 0], [width, 0], [width, height]];
    case 'bentConnector3': return [[0, 0], [x, 0], [x, height], [width, height]];
    case 'bentConnector4': return [[0, 0], [x, 0], [x, y], [width, y], [width, height]];
    case 'bentConnector5': return [[0, 0], [x, 0], [x, y], [z, y], [z, height], [width, height]];
  }
}

function curvedPath(shape: Shape): PathCommand[] {
  const { width, height } = shape.frame;
  const x = width * adjustment(shape, 'adj1');
  const y = height * adjustment(shape, 'adj2');
  const z = width * adjustment(shape, 'adj3');
  const midpoint = (a: number, b: number) => (a + b) / 2;
  const cubic = (first: Point, second: Point, point: Point): PathCommand => ({ kind: 'cubic', first, second, point });
  const commands: PathCommand[] = [{ kind: 'move', point: [0, 0] }];
  switch (shape.geometry) {
    case 'curvedConnector2':
      commands.push(cubic([width / 2, 0], [width, height / 2], [width, height]));
      break;
    case 'curvedConnector3':
      commands.push(cubic([x / 2, 0], [x, height / 4], [x, height / 2]),
        cubic([x, height * 0.75], [midpoint(x, width), height], [width, height]));
      break;
    case 'curvedConnector4': {
      const across = midpoint(x, width);
      commands.push(cubic([x / 2, 0], [x, y / 4], [x, y / 2]),
        cubic([x, y * 0.75], [midpoint(x, across), y], [across, y]),
        cubic([midpoint(across, width), y], [width, midpoint(y, height)], [width, height]));
      break;
    }
    default: {
      const across = midpoint(x, z);
      const down = midpoint(y, height);
      commands.push(cubic([x / 2, 0], [x, y / 4], [x, y / 2]),
        cubic([x, y * 0.75], [midpoint(x, across), y], [across, y]),
        cubic([midpoint(across, z), y], [z, midpoint(y, down)], [z, down]),
        cubic([z, midpoint(down, height)], [midpoint(z, width), height], [width, height]));
    }
  }
  return commands;
}

export function tracePath(ctx: CanvasRenderingContext2D, commands: PathCommand[]): Point[] | undefined {
  ctx.beginPath();
  const tangents: Point[] = [];
  let closed = false;
  let subpaths = 0;
  for (const command of commands) {
    switch (command.kind) {
      case 'move': ctx.moveTo(...command.point); tangents.push(command.point); subpaths++; break;
      case 'line': ctx.lineTo(...command.point); tangents.push(command.point); break;
      case 'quad':
        ctx.quadraticCurveTo(...command.control, ...command.point);
        tangents.push(command.control, command.point);
        break;
      case 'cubic':
        ctx.bezierCurveTo(...command.first, ...command.second, ...command.point);
        tangents.push(command.first, command.second, command.point);
        break;
      case 'arc': {
        const { center: [x, y], radii: [rx, ry], start, end } = command;
        ctx.ellipse(x, y, rx, ry, 0, start, end, end < start);
        const at = (angle: number): Point => [x + rx * Math.cos(angle), y + ry * Math.sin(angle)];
        const delta = Math.sign(end - start) * 0.0001;
        tangents.push(at(start + delta), at(end - delta), at(end));
        break;
      }
      case 'close': ctx.closePath(); closed = true; break;
    }
  }
  return !closed && subpaths === 1 && tangents.length > 1 ? tangents : undefined;
}

export function traceShape(ctx: CanvasRenderingContext2D, shape: Shape): Point[] | undefined {
  const { width, height } = shape.frame;
  if (curvedConnectors.has(shape.geometry)) return tracePath(ctx, curvedPath(shape));
  ctx.beginPath();
  if (tracePreset(ctx, shape)) return;
  const path = openPoints(shape, width, height);
  if (path) {
    ctx.moveTo(...path[0]);
    for (const point of path.slice(1)) ctx.lineTo(...point);
    return path;
  }
  let polygon: Point[] | undefined;
  switch (shape.geometry) {
    case 'flowChartConnector':
    case 'ellipse': ctx.ellipse(width / 2, height / 2, width / 2, height / 2, 0, 0, 2 * Math.PI); break;
    case 'flowChartTerminator': ctx.roundRect(0, 0, width, height, Math.min(width / 6, height / 2)); break;
    case 'roundRect':
      ctx.roundRect(0, 0, width, height, Math.min(width, height) * pin(adjustment(shape, 'adj', 1 / 6), 0.5));
      break;
    case 'triangle': polygon = [[width * pin(adjustment(shape, 'adj'), 1), 0], [width, height], [0, height]]; break;
    case 'hexagon': {
      const inset = pin(Math.min(width, height) * adjustment(shape, 'adj', 0.25), width / 2);
      const rise = height * Math.sqrt(3) / 4 * Math.max(0, adjustment(shape, 'vf', 1.1547));
      polygon = [[0, height / 2], [inset, height / 2 - rise], [width - inset, height / 2 - rise],
        [width, height / 2], [width - inset, height / 2 + rise], [inset, height / 2 + rise]];
      break;
    }
    case 'flowChartDecision':
    case 'diamond': polygon = [[width / 2, 0], [width, height / 2], [width / 2, height], [0, height / 2]]; break;
    case 'flowChartInputOutput': {
      const slope = width / 5;
      polygon = [[slope, 0], [width, 0], [width - slope, height], [0, height]];
      break;
    }
    case 'chevron': {
      const notch = pin(Math.min(width, height) * adjustment(shape, 'adj'), width);
      polygon = [[0, 0], [width - notch, 0], [width, height / 2], [width - notch, height], [0, height], [notch, height / 2]];
      break;
    }
    case 'rightArrow':
    case 'leftArrow':
    case 'upArrow':
    case 'downArrow':
    case 'leftRightArrow':
    case 'upDownArrow': polygon = arrowPoints(shape, width, height); break;
    default: ctx.rect(0, 0, width, height);
  }
  if (polygon) {
    ctx.moveTo(...polygon[0]);
    for (const point of polygon.slice(1)) ctx.lineTo(...point);
    ctx.closePath();
  }
}

function paintEnd(ctx: CanvasRenderingContext2D, tip: Point, neighbor: Point | undefined, stroke: Stroke, end: LineEnd | undefined) {
  if (!end || !neighbor) return;
  const length = stroke.width * end.length;
  const halfWidth = stroke.width * end.width / 2;
  ctx.save();
  ctx.translate(...tip);
  ctx.rotate(Math.atan2(tip[1] - neighbor[1], tip[0] - neighbor[0]));
  ctx.setLineDash([]);
  ctx.beginPath();
  if (end.type === 'oval') ctx.ellipse(-length / 2, 0, length / 2, halfWidth, 0, 0, 2 * Math.PI);
  else if (end.type === 'diamond') {
    ctx.moveTo(0, 0);
    ctx.lineTo(-length / 2, -halfWidth);
    ctx.lineTo(-length, 0);
    ctx.lineTo(-length / 2, halfWidth);
    ctx.closePath();
  } else {
    ctx.moveTo(-length, -halfWidth);
    ctx.lineTo(0, 0);
    ctx.lineTo(-length, halfWidth);
    if (end.type === 'stealth') ctx.lineTo(-length * 0.7, 0);
    if (end.type !== 'arrow') ctx.closePath();
  }
  if (end.type === 'arrow') ctx.stroke();
  else {
    ctx.fillStyle = stroke.color;
    ctx.fill();
  }
  ctx.restore();
}

export function paintEnds(ctx: CanvasRenderingContext2D, path: Point[], stroke: Stroke) {
  if (stroke.start) {
    const first = path[0];
    paintEnd(ctx, first, path.find(([x, y]) => x !== first[0] || y !== first[1]), stroke, stroke.start);
  }
  if (stroke.end) {
    const last = path.at(-1)!;
    let index = path.length - 2;
    while (index >= 0 && path[index][0] === last[0] && path[index][1] === last[1]) index--;
    paintEnd(ctx, last, path[index], stroke, stroke.end);
  }
}
