import type { Frame, Paragraph, TextBody, TextRun } from './model';
import { eastAsianCharacter, fontFamilyForText, fontStack } from './fonts';

type Extent = Pick<Frame, 'width' | 'height'>;
type Transform = [number, number, number, number, number, number];

// Layout in reading order. Paint, hit testing and selection use the same logical-to-frame transform.
export function textAxes(body: TextBody, frame: Extent): { body: TextBody; frame: Extent; transform?: Transform } {
  if (!body.direction || body.direction === 'horz') return { body, frame };
  const reverse = body.direction === 'vert270';
  const [top, right, bottom, left] = body.padding;
  return {
    body: { ...body, padding: reverse ? [left, top, right, bottom] : [right, bottom, left, top] },
    frame: { width: frame.height, height: frame.width },
    transform: reverse ? [0, -1, 1, 0, 0, frame.height] : [0, 1, -1, 0, frame.width, 0],
  };
}

interface TextPiece extends TextRun {
  upright?: boolean;
  display: string;
  extra?: number;
  start: number;
  end: number;
  font: string;
  width: number;
  ascent: number;
  descent: number;
  rise: number;
}

interface TextLine {
  pieces: TextPiece[];
  trailing: TextPiece[];
  start: number;
  end: number;
  width: number;
  height: number;
  ascent: number;
  left: number;
  available: number;
  softBreak: boolean;
  bullet?: { piece: TextPiece; left: number };
}

const tokenizer = /\r\n|[\r\n\t]|[^\S\r\n\t]+|[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff01-\uff60]|[^\s\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff01-\uff60]+/gu;
const leadingPunctuation = /^[、。，．！；：？）》」』】〕〉]/u;
const trailingPunctuation = /[（《「『【〔〈]$/u;
const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });

function applyFont(ctx: CanvasRenderingContext2D, font: string, style: TextRun['style']) {
  ctx.font = font;
  if ('fontKerning' in ctx) ctx.fontKerning = style.kerning === undefined ? 'auto'
    : style.size >= style.kerning ? 'normal' : 'none';
  if ('letterSpacing' in ctx) ctx.letterSpacing = (style.spacing ?? 0) + 'px';
}

function displayText(text: string, style: TextRun['style']) {
  return style.caps === 'all' || style.caps === 'small' ? text.toUpperCase() : text;
}

function measure(ctx: CanvasRenderingContext2D, run: TextRun, start = 0, eastAsianVertical = false): TextPiece {
  const { style, text } = run;
  const family = fontFamilyForText(style, text);
  const small = style.caps === 'small' && /\p{Lowercase}/u.test(text);
  const glyph = style.size * (style.baseline ? 0.68 : 1) * (small ? 0.8 : 1);
  const font = `${style.italic ? 'italic ' : ''}${style.bold ? '700' : '400'} ${glyph}px ${fontStack(family)}, Arial, sans-serif`;
  const display = displayText(text, style);
  applyFont(ctx, font, style);
  const metrics = ctx.measureText(display);
  const rise = style.size * (style.baseline ?? 0);
  const upright = eastAsianVertical && eastAsianCharacter.test(text);
  const width = upright ? glyph + (style.spacing ?? 0) : metrics.width + ('letterSpacing' in ctx ? 0 : style.spacing ?? 0);
  return { ...run, font, display, upright, width: Math.max(0, width), rise, start, end: start + text.length,
    ascent: Math.max(0, (metrics.fontBoundingBoxAscent || glyph * 0.85) + rise),
    descent: Math.max(0, (metrics.fontBoundingBoxDescent || glyph * 0.25) - rise) };
}

// Tokenize before splitting by run so a style change does not add a word break.
type PositionedRun = TextRun & { start: number };

function tokensOf(runs: TextRun[], paragraphStart: number): PositionedRun[][] {
  const text = runs.map((run) => run.text).join('');
  const tokens: PositionedRun[][] = [];
  let index = 0;
  let offset = 0;
  let previous = '';
  for (const match of text.matchAll(tokenizer)) {
    const token = match[0];
    const parts: PositionedRun[] = [];
    let consumed = 0;
    while (consumed < token.length && index < runs.length) {
      const run = runs[index];
      const count = Math.min(run.text.length - offset, token.length - consumed);
      if (count > 0) parts.push({ text: run.text.slice(offset, offset + count), style: run.style, start: paragraphStart + match.index + consumed });
      offset += count;
      consumed += count;
      if (offset === run.text.length) { index++; offset = 0; }
    }
    if (previous && !/^\s+$/u.test(previous) && !/^\s+$/u.test(token) &&
      (leadingPunctuation.test(token) || trailingPunctuation.test(previous))) tokens.at(-1)!.push(...parts);
    else tokens.push(parts);
    previous = token;
  }
  return tokens;
}

function measureRun(ctx: CanvasRenderingContext2D, part: PositionedRun, upright: boolean, distribute: boolean) {
  const { style, text, start } = part;
  const split = distribute || (style.spacing && !('letterSpacing' in ctx));
  if (!split && style.caps !== 'small') return [measure(ctx, part, start, upright)];
  // Small caps change the font size only on lowercase runs. Preserve the source
  // offsets even when uppercasing one grapheme produces multiple characters.
  const pieces: TextPiece[] = [];
  let from = 0, lower = false;
  for (const { segment, index } of graphemes.segment(text)) {
    const next = /\p{Lowercase}/u.test(segment);
    if (index && (split || lower !== next)) {
      pieces.push(measure(ctx, { style, text: text.slice(from, index) }, start + from, upright));
      from = index;
    }
    lower = next;
  }
  pieces.push(measure(ctx, { style, text: text.slice(from) }, start + from, upright));
  return pieces;
}

function measureLines(ctx: CanvasRenderingContext2D, paragraph: Paragraph, width: number, wrap: boolean, start: number, upright: boolean): TextLine[] {
  const lines: TextLine[] = [];
  const bullet = paragraph.bullet && measure(ctx, paragraph.bullet);
  const bulletLeft = paragraph.indent + Math.min(paragraph.firstLineIndent, 0);
  const firstLeft = bullet ? Math.max(paragraph.indent, bulletLeft + bullet.width + bullet.style.size * 0.25)
    : paragraph.indent + paragraph.firstLineIndent;
  let left = firstLeft;
  const right = width - paragraph.rightIndent;
  let occupied = 0;
  let pieces: TextPiece[] = [];
  let pending: TextPiece[] = [];
  let lineStart = start;
  const finish = (emptyStyle = paragraph.style, softBreak = false, next?: number) => {
    const label = lines.length === 0 ? bullet : undefined;
    const measured = pieces.length ? pieces : [measure(ctx, { text: ' ', style: emptyStyle })];
    const ascent = measured.reduce((max, piece) => Math.max(max, piece.ascent), label?.ascent ?? 0);
    const descent = measured.reduce((max, piece) => Math.max(max, piece.descent), label?.descent ?? 0);
    const space = paragraph.lineSpacing;
    const height = space ? space.relative ? (ascent + descent) * space.value : space.value : ascent + descent;
    const end = pending.at(-1)?.end ?? pieces.at(-1)?.end ?? lineStart;
    lines.push({ pieces, trailing: pending, start: lineStart, end, width: occupied, height, ascent, left, available: right - left, softBreak,
      bullet: label ? { piece: label, left: bulletLeft } : undefined });
    lineStart = next ?? end;
    left = paragraph.indent;
    occupied = 0;
    pieces = [];
    pending = [];
  };
  const total = (items: TextPiece[]) => items.reduce((sum, item) => sum + item.width, 0);
  const append = (items: TextPiece[]) => {
    const size = total(items);
    if (wrap && pieces.length && left + occupied + total(pending) + size > right) finish(paragraph.style, true, items[0].start);
    if (pending.length) {
      occupied += total(pending);
      pieces.push(...pending);
      pending = [];
    }
    pieces.push(...items);
    occupied += size;
  };
  for (const parts of tokensOf(paragraph.runs, start)) {
    const token = parts.map((part) => part.text).join('');
    if (/^[\r\n]+$/.test(token)) {
      finish(parts[0].style, false, parts[0].start + token.length);
      continue;
    }
    const measured = parts.flatMap(part => measureRun(ctx, part, upright, paragraph.align === 'distributed'));
    if (token === '\t') {
      const cursor = left + occupied + total(pending);
      const tabSize = Math.max(1, paragraph.tabSize ?? 96);
      const stop = paragraph.tabs?.find((position) => position > cursor);
      pending.push({ ...measured[0], text: '', display: '', width: (stop ?? (Math.floor(cursor / tabSize) + 1) * tabSize) - cursor });
      continue;
    }
    if (/^\s+$/u.test(token)) {
      pending.push(...measured);
      continue;
    }
    if (wrap && total(measured) > Math.max(1, right - left)) {
      for (const part of parts) {
        for (const { segment, index } of graphemes.segment(part.text)) {
          append([measure(ctx, { text: segment, style: part.style }, part.start + index, upright)]);
        }
      }
    } else append(measured);
  }
  finish();
  return lines;
}

function paintPiece(ctx: CanvasRenderingContext2D, piece: TextPiece, x: number, baseline: number) {
  baseline -= piece.rise;
  applyFont(ctx, piece.font, piece.style);
  ctx.fillStyle = piece.style.color;
  if (piece.upright) {
    ctx.save();
    ctx.translate(x + piece.width / 2, baseline + (piece.descent - piece.ascent) / 2 + piece.rise);
    ctx.rotate(-Math.PI / 2);
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(piece.display, 0, 0);
    ctx.restore();
  } else if (piece.display) ctx.fillText(piece.display, x, baseline);
  const thickness = Math.max(0.5, piece.style.size / 18);
  if (piece.style.underline) ctx.fillRect(x, baseline + thickness, piece.width, thickness);
  if (piece.style.strike) ctx.fillRect(x, baseline - piece.style.size * 0.3, piece.width, thickness);
}

export function paintText(ctx: CanvasRenderingContext2D, text: TextBody, bounds: Extent) {
  const { body, frame, transform } = textAxes(text, bounds);
  if (transform) {
    ctx.save();
    ctx.transform(...transform);
  }
  const [top, right, bottom, left] = body.padding;
  const width = Math.max(1, frame.width - right - left);
  if (body.clip) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(left, top, width, Math.max(0, frame.height - top - bottom));
    ctx.clip();
  }
  ctx.textBaseline = 'alphabetic';
  ctx.textAlign = 'left';
  for (const { line, x: lineX, y, columnX } of positionedLines(ctx, body, frame)) {
    let x = lineX;
    const baseline = y + line.ascent;
    if (line.bullet) paintPiece(ctx, line.bullet.piece, columnX + line.bullet.left, baseline);
    for (const piece of line.pieces) {
      const advance = piece.width + (piece.extra ?? 0);
      if (piece.style.highlight) {
        ctx.fillStyle = piece.style.highlight;
        ctx.fillRect(x, baseline - piece.ascent, advance, piece.ascent + piece.descent);
      }
      paintPiece(ctx, piece, x, baseline);
      x += advance;
    }
  }
  if (body.clip) ctx.restore();
  if (transform) ctx.restore();
}

function distributeLine(line: TextLine, gap: number, all: boolean) {
  if (gap <= 0) return;
  const points = line.pieces.filter((piece, i, pieces) => {
    const next = pieces[i + 1];
    if (!next || !piece.text || !next.text) return false;
    if (all) return true;
    if (i && /^ +$/.test(piece.text)) return true;
    if (/\s/u.test(piece.text + next.text)) return false;
    return (eastAsianCharacter.test(piece.text) || eastAsianCharacter.test(next.text))
      && !trailingPunctuation.test(piece.text) && !leadingPunctuation.test(next.text);
  });
  for (const piece of points) piece.extra = gap / points.length;
}

function positionedLines(ctx: CanvasRenderingContext2D, body: TextBody, frame: Pick<Frame, 'width' | 'height'>) {
  const [top, right, bottom, left] = body.padding;
  const innerWidth = Math.max(1, frame.width - right - left);
  const height = Math.max(0, frame.height - top - bottom);
  const count = body.columns ?? 1;
  const gutter = count > 1 ? Math.min(body.columnGap ?? 0, Math.max(0, (innerWidth - count) / (count - 1))) : 0;
  const width = Math.max(1, (innerWidth - gutter * (count - 1)) / count);
  const positioned: { line: TextLine; x: number; y: number; columnX: number; columnWidth: number }[] = [];
  let offset = 0;
  let column = 0;
  let y = 0;
  let used = 0;
  for (const paragraph of body.paragraphs) {
    const lines = measureLines(ctx, paragraph, width, body.wrap, offset, body.direction === 'eaVert');
    offset += paragraph.runs.reduce((sum, run) => sum + run.text.length, 0) + 1;
    for (const [index, line] of lines.entries()) {
      const before = index === 0 ? paragraph.before : 0;
      // Flow in reading order. Only the final column can overflow the text box.
      if (column + 1 < count && y > 0 && y + before + line.height > height + 1e-6) {
        column++;
        y = 0;
      }
      y += before;
      const columnX = left + (body.rtlColumns ? count - 1 - column : column) * (width + gutter);
      const gap = line.available - line.width;
      const x = columnX + line.left + (paragraph.align === 'center' ? gap / 2 : paragraph.align === 'right' ? gap : 0);
      if (paragraph.align === 'distributed' || (paragraph.align === 'justify' && line.softBreak)) {
        distributeLine(line, gap, paragraph.align === 'distributed');
      }
      positioned.push({ line, x, y: top + y, columnX, columnWidth: width });
      y += line.height;
      if (index === lines.length - 1) y += paragraph.after;
      used = Math.max(used, y);
    }
  }
  const spare = Math.max(0, height - used);
  const shift = body.anchor === 'ctr' ? spare / 2 : body.anchor === 'b' ? spare : 0;
  if (shift) for (const entry of positioned) entry.y += shift;
  return positioned;
}

export interface CaretLine {
  columnX: number;
  columnWidth: number;
  y: number;
  height: number;
  stops: { offset: number; x: number }[];
}

export function layoutCarets(ctx: CanvasRenderingContext2D, body: TextBody, frame: Pick<Frame, 'width' | 'height'>): CaretLine[] {
  return positionedLines(ctx, body, frame).map(({ line, x: lineX, y, columnX, columnWidth }) => {
    let x = lineX;
    const stops = [{ offset: line.start, x }];
    const add = (offset: number, position: number) => {
      const last = stops.at(-1)!;
      if (last.offset === offset) last.x = position;
      else stops.push({ offset, x: position });
    };
    const pieces = [...line.pieces, ...line.trailing];
    for (const piece of pieces) {
      const extra = piece.extra ?? 0;
      const width = piece.width + extra;
      applyFont(ctx, piece.font, piece.style);
      let advance = 0;
      add(piece.start, x);
      for (const { index: at, segment } of graphemes.segment(piece.text)) {
        const end = at + segment.length;
        const prefix = piece.text.length <= 256 ? ctx.measureText(displayText(piece.text.slice(0, end), piece.style)).width
          : advance + ctx.measureText(displayText(segment, piece.style)).width;
        advance = Math.min(piece.width, Math.max(advance, prefix));
        if (end < piece.text.length) add(piece.start + end, x + advance + (piece.width ? extra * advance / piece.width : 0));
      }
      x += width;
      add(piece.end, x);
    }
    add(line.end, x);
    return { columnX, columnWidth, y, height: Math.max(1, line.height), stops };
  });
}

// Prefer the clicked column, even when the other column has a closer baseline.
export function closestLine(lines: CaretLine[], x: number, y: number) {
  let best = 0, dx = Infinity, dy = Infinity;
  for (const [index, line] of lines.entries()) {
    const horizontal = Math.max(line.columnX - x, x - line.columnX - line.columnWidth, 0);
    const vertical = Math.max(line.y - y, y - line.y - line.height, 0);
    if (horizontal < dx || (horizontal === dx && vertical < dy)) {
      best = index;
      dx = horizontal;
      dy = vertical;
    }
  }
  return best;
}
