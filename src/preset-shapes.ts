import type { Point, Shape } from './model';

type Path = (ctx: CanvasRenderingContext2D, width: number, height: number, adj?: number) => void;

function polygon(ctx: CanvasRenderingContext2D, points: Point[]) {
  ctx.moveTo(...points[0]);
  for (let i = 1; i < points.length; i++) ctx.lineTo(...points[i]);
  ctx.closePath();
}

function points(coords: Point[]): Path {
  return (ctx, w, h) => polygon(ctx, coords.map(([x, y]) => [w * x, h * y]));
}

const limit = (value: number, max: number) => Math.max(0, Math.min(max, value));

// Normalize the bounding box of the tips, including polygons with no bottom tip.
function radial(count: number, inner?: number): Path {
  const phase = count % 2 === 0 && !inner ? Math.PI / count : 0;
  const tips = Array.from({ length: count }, (_, i) => phase + 2 * Math.PI * i / count);
  const left = Math.min(...tips.map(Math.sin)), right = Math.max(...tips.map(Math.sin));
  const top = Math.min(...tips.map(a => -Math.cos(a))), bottom = Math.max(...tips.map(a => -Math.cos(a)));
  return (ctx, w, h, adj) => {
    const at = (a: number, r: number): Point =>
      [w * (r * Math.sin(a) - left) / (right - left), h * (-r * Math.cos(a) - top) / (bottom - top)];
    const vertices: Point[] = [];
    for (const tip of tips) {
      vertices.push(at(tip, 1));
      if (inner) vertices.push(at(tip + Math.PI / count, limit(adj === undefined ? inner : adj * 2, 1)));
    }
    polygon(ctx, vertices);
  };
}

function ring(slash: boolean): Path {
  return (ctx, w, h, adj = slash ? 0.1875 : 0.25) => {
    const x = w / 2, y = h / 2;
    const inset = limit(adj, 0.5) * Math.min(w, h);
    ctx.ellipse(x, y, x, y, 0, 0, 2 * Math.PI);
    ctx.closePath();
    const rx = x - inset, ry = y - inset;
    if (rx <= 0 || ry <= 0) return;
    // Counter-wound holes also work when the path is used as an image mask.
    const gap = slash ? Math.asin(Math.min(1, inset * Math.hypot(rx, ry) / (4 * rx * ry))) : 0;
    for (const angle of slash ? [Math.PI / 4, 5 * Math.PI / 4] : [0]) {
      const start = angle - gap;
      ctx.moveTo(x + rx * Math.cos(start), y + ry * Math.sin(start));
      ctx.ellipse(x, y, rx, ry, 0, start, angle + gap - (slash ? Math.PI : 2 * Math.PI), true);
      ctx.closePath();
    }
  };
}

const paths = new Map<string, Path>([
  ['rtTriangle', points([[0, 0], [1, 1], [0, 1]])],
  ['parallelogram', (ctx, w, h, adj = 0.25) => {
    const a = limit(Math.min(w, h) * adj, w);
    polygon(ctx, [[a, 0], [w, 0], [w - a, h], [0, h]]);
  }],
  ['trapezoid', (ctx, w, h, adj = 0.25) => {
    const a = limit(Math.min(w, h) * adj, w / 2);
    polygon(ctx, [[a, 0], [w - a, 0], [w, h], [0, h]]);
  }],
  ['homePlate', (ctx, w, h, adj = 0.5) => {
    const x = w - limit(Math.min(w, h) * adj, w);
    polygon(ctx, [[0, 0], [x, 0], [w, h / 2], [x, h], [0, h]]);
  }],
  ['pentagon', radial(5)], ['heptagon', radial(7)],
  ['octagon', (ctx, w, h, adj = 0.29289) => {
    const a = limit(adj, 0.5) * Math.min(w, h);
    polygon(ctx, [[a, 0], [w - a, 0], [w, a], [w, h - a], [w - a, h], [a, h], [0, h - a], [0, a]]);
  }],
  ['decagon', radial(10)], ['dodecagon', radial(12)],
  ['star4', radial(4, 0.25)], ['star5', radial(5, 0.38197)], ['star6', radial(6, 0.57735)],
  ['star8', radial(8, 0.75)], ['star10', radial(10, 0.85)], ['star12', radial(12, 0.75)],
  ['star16', radial(16, 0.75)], ['star24', radial(24, 0.75)], ['star32', radial(32, 0.75)],
  ['plus', (ctx, w, h, adj = 0.25) => {
    const a = limit(adj, 0.5) * Math.min(w, h), b = w - a, c = h - a;
    polygon(ctx, [[a, 0], [b, 0], [b, a], [w, a], [w, c], [b, c], [b, h], [a, h],
      [a, c], [0, c], [0, a], [a, a]]);
  }],
  ['frame', (ctx, w, h, adj = 0.125) => {
    const a = limit(adj, 0.5) * Math.min(w, h);
    ctx.rect(0, 0, w, h);
    ctx.rect(a, h - a, w - 2 * a, 2 * a - h);
  }],
  ['donut', ring(false)], ['noSmoking', ring(true)],
  ['heart', (ctx, w, h) => {
    ctx.moveTo(w / 2, h);
    ctx.bezierCurveTo(-w * 0.52, h * 0.25, w * 0.28, -h * 0.33, w / 2, h / 4);
    ctx.bezierCurveTo(w * 0.72, -h * 0.33, w * 1.52, h * 0.25, w / 2, h);
    ctx.closePath();
  }],
  ['lightningBolt', points([[0, 0.17], [0.39, 0], [0.6, 0.28], [0.52, 0.31], [0.77, 0.55],
    [0.69, 0.58], [1, 1], [0.46, 0.68], [0.57, 0.65], [0.23, 0.43], [0.34, 0.39]])],
  ['moon', (ctx, w, h, adj = 0.5) => {
    ctx.ellipse(w, h / 2, w, h / 2, 0, -Math.PI / 2, Math.PI / 2, true);
    ctx.ellipse(w, h / 2, w * (1 - limit(adj, 0.875)), h / 2, 0, Math.PI / 2, -Math.PI / 2);
    ctx.closePath();
  }],
  ['sun', (ctx, w, h, adj = 0.25) => {
    const r = 0.5 - Math.max(0.125, limit(adj, 0.46875));
    ctx.ellipse(w / 2, h / 2, w * r, h * r, 0, 0, Math.PI * 2);
    ctx.closePath();
    const at = (a: number, d: number): Point => [w * (0.5 + d * Math.sin(a)), h * (0.5 - d * Math.cos(a))];
    for (let i = 0; i < 8; i++) {
      const a = i * Math.PI / 4;
      polygon(ctx, [at(a, 0.5), at(a + 0.25, r + 0.05), at(a - 0.25, r + 0.05)]);
    }
  }],
  ['flowChartPreparation', points([[0, 0.5], [1/5, 0], [4/5, 0], [1, 0.5], [4/5, 1], [1/5, 1]])],
  ['flowChartExtract', points([[0.5, 0], [1, 1], [0, 1]])],
  ['flowChartMerge', points([[0, 0], [1, 0], [0.5, 1]])],
  ['flowChartManualInput', points([[0, 1/5], [1, 0], [1, 1], [0, 1]])],
  ['flowChartOffpageConnector', points([[0, 0], [1, 0], [1, 4/5], [0.5, 1], [0, 4/5]])],
  ['flowChartCollate', points([[0, 0], [1, 0], [0, 1], [1, 1]])],
  ['flowChartSort', (ctx, w, h) => {
    polygon(ctx, [[0, h / 2], [w / 2, 0], [w, h / 2], [w / 2, h]]);
    ctx.moveTo(0, h / 2); ctx.lineTo(w, h / 2);
  }],
  ['flowChartDocument', (ctx, w, h) => {
    ctx.moveTo(0, 0); ctx.lineTo(w, 0); ctx.lineTo(w, h * 0.8);
    ctx.bezierCurveTo(w * 0.6, h * 0.76, w * 0.4, h * 1.13, 0, h * 0.93);
    ctx.closePath();
  }],
  ['flowChartPredefinedProcess', (ctx, w, h) => {
    ctx.rect(0, 0, w, h);
    for (const x of [w / 8, 7 * w / 8]) { ctx.moveTo(x, 0); ctx.lineTo(x, h); }
  }],
  ['flowChartInternalStorage', (ctx, w, h) => {
    ctx.rect(0, 0, w, h);
    ctx.moveTo(w / 8, 0); ctx.lineTo(w / 8, h);
    ctx.moveTo(0, h / 8); ctx.lineTo(w, h / 8);
  }],
]);

export const extraPresets = [...paths.keys()];

export function tracePreset(ctx: CanvasRenderingContext2D, shape: Shape) {
  const draw = paths.get(shape.geometry);
  const value = shape.adjustments?.adj;
  draw?.(ctx, shape.frame.width, shape.frame.height, value === undefined ? undefined : value / 100000);
  return !!draw;
}
