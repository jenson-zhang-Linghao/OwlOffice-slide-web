import { t } from './i18n';
import type { Fill, Frame, OuterEffect, Presentation, Shape, Slide, SlideObject, Stroke, Table } from './model';
import { placeholderName } from './slide-design';
import { paintImage, paintFill } from './paint-fill';
import { paintChart } from './chart-render';
import type { TextMatch } from './slide-search';
import { layoutCarets, paintText, textAxes } from './text-layout';
import { paintEnds, tracePath, traceShape } from './shape-path';

function applyStroke(ctx: CanvasRenderingContext2D, stroke: Stroke) {
  ctx.strokeStyle = stroke.color;
  ctx.lineWidth = stroke.width;
  ctx.setLineDash(stroke.dash);
  ctx.lineCap = stroke.cap;
}

function highlight(ctx: CanvasRenderingContext2D, match: TextMatch, frame: Pick<Frame, 'width' | 'height'>) {
  ctx.save();
  const axes = textAxes(match.body, frame);
  if (axes.transform) ctx.transform(...axes.transform);
  ctx.fillStyle = '#ffb90070';
  for (const { stops, y, height } of layoutCarets(ctx, axes.body, axes.frame)) {
    if (match.end <= stops[0].offset || match.start >= stops.at(-1)!.offset) continue;
    const left = stops.slice().reverse().find(stop => stop.offset <= match.start) ?? stops[0];
    const right = stops.find(stop => stop.offset >= match.end) ?? stops.at(-1)!;
    ctx.fillRect(left.x, y, Math.max(2, right.x - left.x), height);
  }
  ctx.restore();
}

interface GroupPaint {
  fill: Fill;
  width: number;
  height: number;
  transform: DOMMatrix;
}

function paintShape(ctx: CanvasRenderingContext2D, shape: Shape, match?: TextMatch, group?: GroupPaint) {
  const { width, height } = shape.frame;
  const fillPath = () => {
    if (shape.fill) paintFill(ctx, shape.fill, width, height);
    else if (shape.inheritFill && group) {
      // Keep the child's path but sample a single fill across the entire group.
      ctx.save();
      ctx.setTransform(group.transform);
      paintFill(ctx, group.fill, group.width, group.height);
      ctx.restore();
    }
  };
  if (shape.paths) {
    for (const path of shape.paths) {
      const ends = tracePath(ctx, path.commands);
      if (path.fill) fillPath();
      if (path.stroke && shape.stroke && shape.stroke.width > 0) {
        applyStroke(ctx, shape.stroke);
        ctx.stroke();
        if (ends) paintEnds(ctx, ends, shape.stroke);
      }
    }
  } else {
    const ends = traceShape(ctx, shape);
    if (!ends) fillPath();
    if (shape.stroke && shape.stroke.width > 0) {
      applyStroke(ctx, shape.stroke);
      ctx.stroke();
      if (ends) paintEnds(ctx, ends, shape.stroke);
    }
  }
  if (shape.text) {
    const bounds = shape.textTransform ?? shape.textBounds;
    ctx.save();
    if (shape.textTransform) transformObject(ctx, shape.textTransform);
    else if (bounds) ctx.translate(bounds.x, bounds.y);
    if (match?.owner === shape) highlight(ctx, match, bounds ?? shape.frame);
    paintText(ctx, shape.text, bounds ?? shape.frame);
    ctx.restore();
  }
}

function paintTable(ctx: CanvasRenderingContext2D, table: Table, match?: TextMatch) {
  if (table.fill) {
    ctx.beginPath();
    ctx.rect(0, 0, table.frame.width, table.frame.height);
    paintFill(ctx, table.fill, table.frame.width, table.frame.height);
  }
  for (const cell of table.cells) {
    if (!cell.fill && !cell.text) continue;
    ctx.save();
    ctx.translate(cell.x, cell.y);
    if (cell.fill) {
      ctx.beginPath();
      ctx.rect(0, 0, cell.width, cell.height);
      paintFill(ctx, cell.fill, cell.width, cell.height);
    }
    if (match?.owner === table && cell.text === match.body) highlight(ctx, match, cell);
    if (cell.text) paintText(ctx, cell.text, cell);
    ctx.restore();
  }
  for (const { x1, y1, x2, y2, stroke } of table.edges) {
    if (!(stroke.width > 0)) continue;
    applyStroke(ctx, stroke);
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
  }
}

function paintEffects(ctx: CanvasRenderingContext2D, frame: Frame, effects: OuterEffect[],
  paint: (target: CanvasRenderingContext2D, left: number, top: number) => void, strokeWidth = 0) {
  const transform = ctx.getTransform();
  const scale = Math.max(Math.hypot(transform.a, transform.b), Math.hypot(transform.c, transform.d));
  const scaled = effects.map((effect) => ({
    color: effect.color,
    blur: Math.max(0, Math.min(200, effect.blur * scale)),
    x: effect.rotate ? transform.a * effect.x + transform.c * effect.y : effect.x * scale,
    y: effect.rotate ? transform.b * effect.x + transform.d * effect.y : effect.y * scale,
  }));
  const reach = Math.min(4096, Math.max(...scaled.map(({ x, y, blur }) => Math.hypot(x, y) + blur * 2)));
  const padding = Math.max(2, strokeWidth * scale * 4);
  const corners = [[0, 0], [frame.width, 0], [0, frame.height], [frame.width, frame.height]]
    .map(([x, y]) => transform.transformPoint({ x, y }));
  const left = Math.max(-reach, Math.floor(Math.min(...corners.map((p) => p.x)) - padding));
  const top = Math.max(-reach, Math.floor(Math.min(...corners.map((p) => p.y)) - padding));
  const right = Math.min(ctx.canvas.width + reach, Math.ceil(Math.max(...corners.map((p) => p.x)) + padding));
  const bottom = Math.min(ctx.canvas.height + reach, Math.ceil(Math.max(...corners.map((p) => p.y)) + padding));
  if (right <= left || bottom <= top || (right - left) * (bottom - top) > 4096 ** 2) return;
  const surface = document.createElement('canvas');
  surface.width = Math.ceil(right - left);
  surface.height = Math.ceil(bottom - top);
  const mask = surface.getContext('2d');
  if (!mask) return;
  transform.e -= left;
  transform.f -= top;
  mask.setTransform(transform);
  paint(mask, left, top);

  ctx.save();
  ctx.resetTransform();
  // Place the source outside the canvas so only the projected shadow is visible.
  const shift = surface.width + Math.max(0, left) + 1;
  for (const effect of scaled) {
    ctx.shadowColor = effect.color;
    ctx.shadowBlur = effect.blur;
    ctx.shadowOffsetX = effect.x + shift;
    ctx.shadowOffsetY = effect.y;
    ctx.drawImage(surface, left - shift, top);
  }
  ctx.restore();
}

function transformObject(ctx: CanvasRenderingContext2D, { x, y, width, height, rotation, flipX, flipY }: Frame) {
  ctx.translate(x + width / 2, y + height / 2);
  ctx.rotate(rotation);
  ctx.scale(flipX ? -1 : 1, flipY ? -1 : 1);
  ctx.translate(-width / 2, -height / 2);
}

// Adjacent antialiased edges otherwise show a hairline of the background at
// fractional zoom. Fill unadorned shared rectangles as one nonzero path.
function traceSharedRects(ctx: CanvasRenderingContext2D, objects: SlideObject[]): boolean {
  return objects.every(object => {
    if (object.hidden) return true;
    if ((object.kind !== 'group' && object.kind !== 'shape') || !object.inheritFill || object.fill || object.effects) return false;
    const { width, height, flipX, flipY } = object.frame;
    if (width <= 0 || height <= 0 || flipX !== flipY) return false;
    if (object.kind === 'shape' && (object.geometry !== 'rect' || object.paths || object.stroke || object.text)) return false;
    ctx.save();
    transformObject(ctx, object.frame);
    let ok = true;
    if (object.kind === 'group') {
      const child = object.childFrame;
      if (child.width <= 0 || child.height <= 0) ok = false;
      else {
        ctx.scale(width / child.width, height / child.height);
        ctx.translate(-child.x, -child.y);
        ok = traceSharedRects(ctx, object.children);
      }
    } else ctx.rect(0, 0, width, height);
    ctx.restore();
    return ok;
  });
}

function paintObject(ctx: CanvasRenderingContext2D, object: SlideObject, match?: TextMatch,
  group?: GroupPaint, mask = false) {
  const { width, height } = object.frame;
  if (object.hidden || width < 0 || height < 0) return;
  ctx.save();
  transformObject(ctx, object.frame);
  // A group shadow is based on its composited silhouette. Do not recursively
  // create additional shadow layers when painting descendants into the mask.
  if (!mask && 'effects' in object && object.effects?.length) {
    paintEffects(ctx, object.frame, object.effects, (target, left, top) => {
      const inherited = group && { ...group, transform: new DOMMatrix().translate(-left, -top).multiply(group.transform) };
      paintContent(target, object, undefined, inherited, true);
    }, object.kind === 'shape' ? object.stroke?.width : undefined);
  }
  paintContent(ctx, object, match, group, mask);
  ctx.restore();
}

function paintContent(ctx: CanvasRenderingContext2D, object: SlideObject, match: TextMatch | undefined,
  group: GroupPaint | undefined, mask: boolean) {
  const { width, height } = object.frame;
  if (object.kind === 'group') {
    const child = object.childFrame;
    if (!child.width || !child.height) return;
    const shared = object.fill ? { fill: object.fill, width, height, transform: ctx.getTransform() }
      : object.inheritFill ? group : undefined;
    ctx.scale(width / child.width, height / child.height);
    ctx.translate(-child.x, -child.y);
    if (shared && object.children.length > 1) {
      ctx.beginPath();
      if (traceSharedRects(ctx, object.children)) {
        ctx.setTransform(shared.transform);
        paintFill(ctx, shared.fill, shared.width, shared.height);
        return;
      }
    }
    for (const entry of object.children) paintObject(ctx, entry, match, shared, mask);
  } else if (object.kind === 'table') paintTable(ctx, object, match);
  else if (object.kind === 'chart') paintChart(ctx, object);
  else if (object.kind === 'shape') paintShape(ctx, object, match, group);
  else {
    if (object.geometry && object.geometry !== 'rect') {
      const open = traceShape(ctx, { kind: 'shape', geometry: object.geometry, frame: object.frame, adjustments: object.adjustments });
      if (!open) ctx.clip();
    }
    paintImage(ctx, object.fill, width, height);
  }
}

function paintPrompt(ctx: CanvasRenderingContext2D, object: SlideObject, gallery: boolean, guide = false, editing = false) {
  if (object.kind !== 'shape' || !object.placeholder || (!guide && !object.editableText && object.placeholder.role !== 'pic')) return;
  const filled = object.text?.paragraphs.some(p => p.runs.some(run => run.text.length));
  if (!guide && filled) return;
  const { width, height } = object.frame;
  if (width <= 0 || height <= 0) return;
  const label = placeholderName(object.placeholder);
  const unit = 1 / Math.max(0.001, ctx.getTransform().a);
  ctx.save();
  transformObject(ctx, object.frame);
  ctx.strokeStyle = '#6a829e';
  ctx.lineWidth = unit;
  ctx.setLineDash(gallery ? [3 * unit, 2 * unit] : [5 * unit, 4 * unit]);
  ctx.strokeRect(0, 0, width, height);
  if (gallery) {
    ctx.fillStyle = '#7697bc30';
    ctx.fillRect(0, 0, width, height);
  } else if (!guide && object.prompt) {
    ctx.beginPath();
    ctx.rect(0, 0, width, height);
    ctx.clip();
    ctx.globalAlpha = 0.6;
    paintText(ctx, object.prompt, object.frame);
  } else if (!filled && !editing) {
    ctx.fillStyle = object.text?.paragraphs[0]?.style.color ?? '#68778b';
    ctx.globalAlpha = 0.55;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    const prompt = guide ? label : t('双击添加') + label;
    const size = label === t('标题') ? 40 : 26;
    if (object.text?.direction === 'eaVert') {
      const step = Math.min(width * 0.8, height * 0.92 / prompt.length, size * 1.2);
      ctx.font = step / 1.2 + 'px "PingFang SC", sans-serif';
      for (const [i, glyph] of [...prompt].entries()) {
        ctx.fillText(glyph, width / 2, height / 2 + step * (i - (prompt.length - 1) / 2));
      }
    } else {
      ctx.font = Math.min(height * 0.55, size) + 'px "PingFang SC", sans-serif';
      ctx.fillText(prompt, width / 2, height / 2, width * 0.92);
    }
  }
  ctx.restore();
}

export function paintSlide(canvas: HTMLCanvasElement, doc: Presentation, slide: Slide, width: number, height: number,
  prompts?: 'gallery' | { editing?: number; cropping?: number; match?: TextMatch; readOnly?: boolean }, pixelRatio = window.devicePixelRatio || 1) {
  const ratio = Math.min(pixelRatio, 3, 4096 / Math.max(width, height));
  canvas.width = Math.max(1, Math.round(width * ratio));
  canvas.height = Math.max(1, Math.round(height * ratio));
  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  ctx.setTransform(canvas.width / doc.width, 0, 0, canvas.height / doc.height, 0, 0);
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, doc.width, doc.height);
  if (slide.background) {
    ctx.beginPath();
    ctx.rect(0, 0, doc.width, doc.height);
    paintFill(ctx, slide.background, doc.width, doc.height);
  }
  if (!slide.hideMaster) for (const object of slide.masterObjects ?? []) paintObject(ctx, object);
  for (const object of slide.layoutObjects ?? []) paintObject(ctx, object);
  for (const [index, object] of slide.objects.entries()) {
    if (object.hidden) continue;
    if (prompts && prompts !== 'gallery' && prompts.cropping === index && object.kind === 'picture') {
      const { width, height } = object.frame;
      const [l, t, r, b] = object.fill.crop;
      const w = width / (1 - l - r), h = height / (1 - t - b);
      ctx.save();
      transformObject(ctx, object.frame);
      ctx.beginPath();
      ctx.rect(-l * w, -t * h, w, h);
      ctx.rect(0, 0, width, height);
      ctx.clip('evenodd');
      ctx.globalAlpha = 0.32;
      ctx.drawImage(object.fill.image, -l * w, -t * h, w, h);
      ctx.restore();
    }
    paintObject(ctx, object, prompts && prompts !== 'gallery' && prompts.match?.index === index ? prompts.match : undefined);
    if (slide.design?.kind === 'layout' && object.placeholder) {
      paintPrompt(ctx, object, !prompts, true, !!prompts && prompts !== 'gallery' && prompts.editing === index);
    } else if (prompts && (prompts === 'gallery' || (!prompts.readOnly && index !== prompts.editing))) paintPrompt(ctx, object, prompts === 'gallery');
  }
}
