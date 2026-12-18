import { t } from './i18n';
import type { Attachment, Frame, Point, Presentation, Shape, SlideObject } from './model';
import { rotatePoint } from './object-resize';
import { frameCenter } from './object-rotation';
import { traceShape } from './shape-path';

export const connectorTypes = {
  straightConnector1: '直线连接符', bentConnector3: '肘形连接符', curvedConnector3: '曲线连接符',
} as const;
export type ConnectorType = keyof typeof connectorTypes;
export type Connector = SlideObject & Shape & { connector: NonNullable<Shape['connector']> };
export const isConnector = (object?: SlideObject): object is Connector => object?.kind === 'shape' && !!object.connector;
let sequence = 0;
const newKey = () => 'local-' + ++sequence;

function world(frame: Frame, x: number, y: number): Point {
  const [cx, cy] = frameCenter(frame);
  const [dx, dy] = rotatePoint([x * frame.width * (frame.flipX ? -1 : 1), y * frame.height * (frame.flipY ? -1 : 1)], frame.rotation);
  return [cx + dx, cy + dy];
}

export function endpoints(line: Connector): [Point, Point] {
  const y = line.geometry === 'lineInv' ? 0.5 : -0.5;
  return [world(line.frame, -0.5, y), world(line.frame, 0.5, -y)];
}

function lineFrame([x, y]: Point, [u, v]: Point, inverse = false): Frame {
  return { x: Math.min(x, u), y: Math.min(y, v), width: Math.abs(u - x), height: Math.abs(v - y),
    flipX: u < x, flipY: (v < y) !== inverse, rotation: 0 };
}

const distance = (a: Point, b: Point) => Math.hypot(a[0] - b[0], a[1] - b[1]);
const anchors: Point[] = [[0, -0.5], [-0.5, 0], [0, 0.5], [0.5, 0]];
type Port = { point: Point; link: Attachment };

export function ports(object: SlideObject): Port[] {
  const target = object.linkKey;
  if (!target || isConnector(object) || object.origin?.readOnly) return [];
  const ellipse = (object.kind === 'shape' || object.kind === 'picture') &&
    (object.geometry === 'ellipse' || object.geometry === 'flowChartConnector');
  return anchors.map(([x, y], i) => ({ point: world(object.frame, x, y), link: { target, site: ellipse ? i * 2 : i } }));
}

export function withKeys(objects: SlideObject[]) {
  return objects.map(o => o.linkKey || o.origin?.readOnly ? o : { ...o, linkKey: newKey() });
}

// Pasting should connect to the new copies, never to the originals on either slide.
export function relinkCopies(objects: SlideObject[]): SlideObject[] {
  const keys = new Map(objects.map(o => [o.linkKey, newKey()]));
  const remap = (link?: Attachment) => {
    const target = link && keys.get(link.target);
    return link && target ? { ...link, target } : undefined;
  };
  return objects.map(o => {
    const linkKey = o.linkKey ? keys.get(o.linkKey) : newKey();
    if (isConnector(o)) return { ...o, linkKey, connector: { start: remap(o.connector.start), end: remap(o.connector.end) } };
    if (o.kind === 'group' && !o.diagramPart) return { ...o, linkKey, children: relinkCopies(o.children) };
    return { ...o, linkKey };
  });
}

export function createConnector(deck: Presentation, targets: SlideObject[], geometry: ConnectorType, arrow: boolean): Connector {
  let pair: [Port, Port] | undefined;
  if (targets.length === 2) {
    for (const a of ports(targets[0])) for (const b of ports(targets[1])) {
      if (distance(a.point, b.point) < 1) continue;
      if (!pair || distance(a.point, b.point) < distance(pair[0].point, pair[1].point)) pair = [a, b];
    }
  }
  const frame = lineFrame(pair?.[0].point ?? [deck.width * 0.35, deck.height * 0.4],
    pair?.[1].point ?? [deck.width * 0.65, deck.height * 0.6]);
  return { kind: 'shape', geometry, name: t(connectorTypes[geometry]), frame, linkKey: newKey(),
    connector: { start: pair?.[0].link, end: pair?.[1].link },
    stroke: { width: 3, color: '#2B579A', cap: 'round', dash: [], end: arrow ? { type: 'triangle', length: 3, width: 3 } : undefined } };
}

export function dragEndpoint(line: Connector, end: 0 | 1, point: Point, objects: SlideObject[], tolerance: number): Connector {
  const points = endpoints(line);
  let closest: Port | undefined;
  if (tolerance > 0) for (const object of objects) for (const port of object.hidden ? [] : ports(object)) {
    const d = distance(point, port.point);
    if (d <= tolerance) { tolerance = d; closest = port; }
  }
  points[end] = closest?.point ?? point;
  if (distance(...points) < 1) return line;
  return { ...line, frame: lineFrame(...points, line.geometry === 'lineInv'),
    connector: { ...line.connector, [end ? 'end' : 'start']: closest?.link } };
}

// Preserve imported routing until an endpoint's target actually moves.
export function followConnections(before: SlideObject[], after: SlideObject[]): SlideObject[] {
  if (before === after || !after.some(isConnector)) return after;
  const previous = new Map(before.map(o => [o.linkKey, o]));
  const current = new Map(after.map(o => [o.linkKey, o]));
  return after.map(line => {
    if (!isConnector(line) || !line.linkKey) return line;
    const old = previous.get(line.linkKey);
    if (!isConnector(old) || old.connector !== line.connector) return line;
    const moved = old.frame !== line.frame;
    const points = endpoints(line);
    const links = { ...line.connector };
    let changed = false;
    for (const [i, name] of (['start', 'end'] as const).entries()) {
      const link = links[name];
      if (!link) continue;
      const target = current.get(link.target);
      const prior = previous.get(link.target);
      if (!prior || (!moved && prior.frame === target?.frame)) continue;
      const port = target && ports(target).find(p => p.link.site === link.site);
      if (!port || (moved && prior.frame === target?.frame)) delete links[name];
      else points[i] = port.point;
      changed = true;
    }
    return changed ? { ...line, connector: links, frame: lineFrame(...points, line.geometry === 'lineInv') } : line;
  });
}

let hitContext: CanvasRenderingContext2D | null;
export function hitsConnector(line: Connector, point: Point, tolerance: number) {
  const ctx = hitContext ??= document.createElement('canvas').getContext('2d');
  if (!ctx) return false;
  const f = line.frame;
  const [x, y] = frameCenter(f);
  const [dx, dy] = rotatePoint([point[0] - x, point[1] - y], -f.rotation);
  traceShape(ctx, line);
  ctx.lineWidth = (line.stroke?.width ?? 1) + 2 * tolerance;
  ctx.lineCap = 'round';
  return ctx.isPointInStroke(f.width / 2 + dx * (f.flipX ? -1 : 1), f.height / 2 + dy * (f.flipY ? -1 : 1));
}
