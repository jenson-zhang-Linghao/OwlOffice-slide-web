import { frameMatrix, groupTarget, nestedShape, replaceNested } from './group-target';
import { t } from './i18n';
import { cellAt, cellShape, updateCell, type TableObject } from './table-edit';
import { canIndent } from './lists';
import { changedRange, mergeRunStyles, type RunStyle, type TextChange, type TextEdit, type TextFormat } from './edit-text';
import { editObjectText, resolveRunStyle, emptyTextBody, objectText, stylesInRange } from './edit-session';
import type { Frame, Point, Presentation, Shape, SlideObject, TextBody } from './model';
import { closestLine, layoutCarets, textAxes, type CaretLine } from './text-layout';

type TextShape = Shape & SlideObject;
type Extent = Pick<Frame, 'width' | 'height'>;

interface InlineHost {
  size: () => Pick<Presentation, 'width' | 'height'> | undefined;
  commit: (index: number, shape: SlideObject, draft: boolean) => void;
  repaint: () => void;
  history: (redo: boolean) => void;
  selectionChanged: () => void;
  clipboardError: (message: string) => void;
}

interface Editing {
  index: number;
  shape: TextShape;
  draft: boolean;
  versions: WeakSet<SlideObject>;
  cell?: { table: TableObject; position: number };
  group?: { root: SlideObject; path: number[]; matrix: DOMMatrix };
}

interface EditLayout {
  body: TextBody;
  bounds: Extent;
  matrix: DOMMatrix;
  lines: CaretLine[];
}

interface InputState { value: string; start: number; end: number }

const words = new Intl.Segmenter(undefined, { granularity: 'word' });
const xmlText = (value: string) => value.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '');

function matchChange(before: InputState, value: string, caret: number, inputType: string): TextChange {
  let { start, end } = before;
  const removed = before.value.length - value.length;
  if (removed > 0 && start === end) {
    if (inputType.endsWith('Backward')) start = caret;
    else end += removed;
  }
  const endOfInsert = value.length - (before.value.length - end);
  if (start <= end && start <= endOfInsert && before.value.slice(0, start) === value.slice(0, start) &&
    before.value.slice(end) === value.slice(endOfInsert)) {
    return { start, end, text: value.slice(start, endOfInsert) };
  }
  return changedRange(before.value, value);
}

function stopAt(line: CaretLine, offset: number) {
  return line.stops.find((stop) => stop.offset >= offset) ?? line.stops.at(-1)!;
}

function nearestStop(line: CaretLine, x: number) {
  return line.stops.reduce((closest, stop) => Math.abs(stop.x - x) < Math.abs(closest.x - x) ? stop : closest);
}

export class InlineTextEditor {
  private editing?: Editing;
  private composition?: InputState;
  private before?: InputState;
  private metrics?: EditLayout;
  private lineHint?: number;
  private preferredX?: number;
  private drag?: { pointer: number; anchor: number };
  private blink = 0;
  private caretVisible = true;
  private typing?: { offset: number; style: RunStyle };

  constructor(private readonly paper: HTMLElement, private readonly canvas: HTMLCanvasElement,
    private readonly overlay: HTMLCanvasElement, private readonly input: HTMLTextAreaElement, private readonly host: InlineHost) {
    input.addEventListener('beforeinput', (event) => {
      if (!this.editing || this.composition) return;
      if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') {
        if (event.cancelable) {
          event.preventDefault();
          this.host.history(event.inputType === 'historyRedo');
        }
        return;
      }
      this.before = this.inputState();
    });
    input.addEventListener('input', (event) => {
      if (this.composition) {
        this.refresh();
        return;
      }
      this.applyInput((event as InputEvent).inputType);
    });
    input.addEventListener('compositionstart', () => {
      if (this.editing) this.composition = this.inputState();
    });
    input.addEventListener('compositionend', (event) => {
      const before = this.composition;
      if (!before || !this.editing) return;
      this.composition = undefined;
      if (event.data) {
        if (input.value === before.value) {
          input.value = before.value.slice(0, before.start) + event.data + before.value.slice(before.end);
          input.setSelectionRange(before.start + event.data.length, before.start + event.data.length);
        }
        this.before = before;
        this.applyInput('insertFromComposition');
      } else {
        input.value = before.value;
        input.setSelectionRange(before.start, before.end);
        this.refresh();
      }
    });
    input.addEventListener('select', () => this.resetCaret());
    input.addEventListener('keyup', () => this.resetCaret());
    input.addEventListener('keydown', (event) => this.keydown(event));
    input.addEventListener('blur', (event) => {
      if (!(event.relatedTarget instanceof Element && event.relatedTarget.closest('[data-text-tools]'))) this.finish();
    });
    document.addEventListener('focusin', (event) => {
      if (this.editing && event.target instanceof Element && event.target !== input && !event.target.closest('[data-text-tools]')) this.finish();
    });
    canvas.addEventListener('pointerdown', (event) => this.pointerDown(event), true);
    canvas.addEventListener('pointermove', (event) => this.pointerMove(event), true);
    for (const type of ['pointerup', 'pointercancel', 'lostpointercapture'] as const) {
      canvas.addEventListener(type, (event) => {
        if (event.pointerId !== this.drag?.pointer) return;
        event.stopPropagation();
        this.drag = undefined;
      }, true);
    }
    canvas.addEventListener('dblclick', (event) => this.doubleClick(event), true);
  }

  get active() { return Boolean(this.editing); }
  get index() { return this.editing?.index; }
  get cellPosition() { return this.editing?.cell?.position; }
  get hasSelection() { return Boolean(this.editing && !this.composition && this.input.selectionStart !== this.input.selectionEnd); }

  formatState() {
    const state = this.editing;
    if (!state) return;
    const { start, end } = this.inputState();
    const styles = stylesInRange(state.shape, start, end);
    const typing = this.typing;
    if (typing?.offset === start && start === end) {
      styles.runs = styles.runs.map(style => resolveRunStyle(style, typing.style, styles.paragraphs[0]));
    }
    return styles;
  }

  format(style: Omit<TextFormat, 'start' | 'end'>) {
    if (!this.editing || this.composition) return;
    const { start, end } = this.inputState();
    if (style.run && start === end) {
      this.typing = { offset: start, style: mergeRunStyles(this.typing?.style, style.run) };
      this.host.selectionChanged();
    } else this.commit({ ...style, start, end });
    this.refocus();
  }

  refocus() {
    if (!this.editing) return;
    const { anchor, focus } = this.range();
    this.input.focus({ preventScroll: true });
    this.setRange(anchor, focus, this.lineHint);
  }

  async clipboard(action: 'copy' | 'cut' | 'paste') {
    const state = this.editing;
    if (!state || this.composition) return;
    const { start, end, value } = this.inputState();
    if (action !== 'paste' && start === end) return;
    this.input.focus({ preventScroll: true });
    const shape = state.shape;
    let text = '';
    try {
      if (action === 'paste') text = xmlText((await navigator.clipboard.readText()).replace(/\r\n?/g, '\n'));
      else await navigator.clipboard.writeText(value.slice(start, end));
    } catch {
      const shortcuts = { copy: 'C', cut: 'X', paste: 'V' };
      this.host.clipboardError(t("浏览器未允许工具栏访问剪贴板，请使用 Ctrl 或 ⌘ + {0}。", shortcuts[action]));
      return;
    }
    if (action === 'copy' || (action === 'paste' && !text) || this.editing !== state || state.shape !== shape || this.composition ||
      this.input.selectionStart !== start || this.input.selectionEnd !== end) return;
    this.input.value = value.slice(0, start) + text + value.slice(end);
    this.input.setSelectionRange(start + text.length, start + text.length);
    this.commit({ start, end, text });
  }

  beginCell(index: number, table: TableObject, position: number, point?: Point) {
    this.begin(index, cellShape(table, position), false, point, { table, position });
  }

  beginGroup(index: number, root: SlideObject, path: number[], point?: Point) {
    const group = groupTarget(root, path, point, true);
    const shape = group && nestedShape(root, group.path);
    if (shape) this.begin(index, shape, false, point, undefined, group);
  }

  begin(index: number, shape: TextShape, draft: boolean, point?: Point, cell?: Editing['cell'], group?: Editing['group']) {
    this.finish();
    this.editing = { index, shape, draft, cell, group, versions: new WeakSet([group?.root ?? cell?.table ?? shape]) };
    this.paper.setAttribute('data-text-editing', '');
    this.input.hidden = false;
    this.overlay.hidden = false;
    this.input.value = objectText(shape);
    const pick = point && this.pick(point);
    const offset = pick ? pick.offset : this.input.value.length;
    this.setRange(offset, offset, pick?.line);
    this.input.focus({ preventScroll: true });
    if (!matchMedia('(prefers-reduced-motion: reduce)').matches) {
      this.blink = window.setInterval(() => {
        this.caretVisible = !this.caretVisible;
        this.paint();
      }, 530);
    }
    this.refresh();
  }

  finish() {
    if (!this.editing) return;
    if (this.composition) {
      this.before = this.composition;
      this.composition = undefined;
      this.applyInput('insertFromComposition');
    }
    this.editing = undefined;
    this.typing = undefined;
    this.before = undefined;
    this.metrics = undefined;
    if (this.drag && this.canvas.hasPointerCapture(this.drag.pointer)) this.canvas.releasePointerCapture(this.drag.pointer);
    this.drag = undefined;
    this.lineHint = undefined;
    this.preferredX = undefined;
    window.clearInterval(this.blink);
    this.paper.removeAttribute('data-text-editing');
    this.overlay.hidden = true;
    this.input.hidden = true;
    this.host.repaint();
    this.host.selectionChanged();
  }

  restore(object: SlideObject | undefined) {
    const state = this.editing;
    if (!state || !object || !state.versions.has(object)) return false;
    if (object.kind === 'table' && state.cell) {
      state.cell.table = object;
      object = cellShape(object, state.cell.position);
    }
    if (state.group && object) {
      state.group.root = object;
      object = nestedShape(object, state.group.path);
    }
    if (object?.kind !== 'shape') return false;
    const value = objectText(object);
    const change = changedRange(this.input.value, value);
    const at = change.start + change.text.length;
    const selection = this.range();
    const sameText = value === this.input.value;
    this.typing = undefined;
    state.shape = object;
    state.draft = false;
    this.input.value = value;
    this.setRange(sameText ? selection.anchor : at, sameText ? selection.focus : at);
    this.refresh();
    return true;
  }

  preview(objects: SlideObject[]) {
    const state = this.editing;
    if (!state) return objects;
    const shape = this.previewShape();
    if (state.draft) return [...objects, shape];
    if (!this.composition) return objects;
    const preview = state.group ? replaceNested(state.group.root, state.group.path, shape) : state.cell ? updateCell(state.cell.table, state.cell.position, shape) : shape;
    return objects.map((object, index) => index === state.index ? preview : object);
  }

  paint() {
    const state = this.editing;
    const metrics = this.layout();
    const size = this.host.size();
    if (!state || !metrics || !size) return;
    const { width, height } = this.canvas;
    if (this.overlay.width !== width) this.overlay.width = width;
    if (this.overlay.height !== height) this.overlay.height = height;
    const ctx = this.overlay.getContext('2d');
    if (!ctx) return;
    ctx.resetTransform();
    ctx.clearRect(0, 0, width, height);
    ctx.setTransform(width / size.width, 0, 0, height / size.height, 0, 0);
    const unit = size.width / Math.max(1, this.canvas.clientWidth);
    if (state.draft || state.cell || state.group) {
      const draft = this.shapeMatrix(state.shape);
      ctx.save();
      ctx.transform(draft.a, draft.b, draft.c, draft.d, draft.e, draft.f);
      ctx.setLineDash([4 * unit, 3 * unit]);
      ctx.lineWidth = unit;
      ctx.strokeStyle = '#2b579a';
      ctx.strokeRect(0, 0, state.shape.frame.width, state.shape.frame.height);
      ctx.restore();
    }
    const { matrix, lines, bounds } = metrics;
    ctx.transform(matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f);
    const body = metrics.body;
    if (body.clip) {
      const [top, right, bottom, left] = body.padding;
      ctx.save();
      ctx.beginPath();
      ctx.rect(left, top, Math.max(1, bounds.width - right - left), Math.max(0, bounds.height - top - bottom));
      ctx.clip();
    }
    const { start, end } = this.inputState();
    ctx.fillStyle = '#3678d246';
    if (start !== end) {
      for (const [index, line] of lines.entries()) {
        const first = line.stops[0], last = line.stops.at(-1)!;
        const next = lines[index + 1]?.stops[0].offset;
        if (end <= first.offset || start > last.offset || (start === last.offset && next === last.offset)) continue;
        const left = stopAt(line, start).x;
        const right = stopAt(line, end).x;
        const lineBreak = end > last.offset && next !== last.offset;
        ctx.fillRect(left, line.y, Math.max(0, right - left) + (lineBreak ? 5 * unit : 0), line.height);
      }
    }
    const focus = this.range().focus;
    const row = this.lineAt(focus, lines);
    const caret = row === undefined ? undefined : lines[row];
    if (caret) {
      const x = stopAt(caret, focus).x;
      if (start === end && (this.caretVisible || this.composition)) {
        ctx.fillStyle = '#1b3c67';
        ctx.fillRect(x, caret.y, unit, caret.height);
      }
      const position = matrix.transformPoint({ x, y: caret.y });
      const sx = this.canvas.clientWidth / size.width, sy = this.canvas.clientHeight / size.height;
      this.input.style.left = `${Math.max(0, Math.min(this.canvas.clientWidth - 1, position.x * sx))}px`;
      this.input.style.top = `${Math.max(0, Math.min(this.canvas.clientHeight - 1, position.y * sy))}px`;
      this.input.style.height = `${Math.max(1, caret.height * sy)}px`;
    }
    if (body.clip) ctx.restore();
  }

  private inputState(): InputState {
    return { value: this.input.value, start: this.input.selectionStart, end: this.input.selectionEnd };
  }

  private range() {
    const { start, end } = this.inputState();
    return this.input.selectionDirection === 'backward' ? { anchor: end, focus: start } : { anchor: start, focus: end };
  }

  private setRange(anchor: number, focus: number, line?: number) {
    this.lineHint = line;
    this.input.setSelectionRange(Math.min(anchor, focus), Math.max(anchor, focus), focus < anchor ? 'backward' : 'forward');
    this.resetCaret();
  }

  private resetCaret() {
    this.caretVisible = true;
    if (this.editing) {
      if (this.typing && (this.input.selectionStart !== this.typing.offset || this.hasSelection)) this.typing = undefined;
      this.paint();
      this.host.selectionChanged();
    }
  }

  private refresh() {
    this.metrics = undefined;
    this.caretVisible = true;
    this.host.repaint();
    this.host.selectionChanged();
  }

  private applyInput(inputType: string) {
    const state = this.editing;
    if (!state) return;
    const previous = objectText(state.shape);
    const value = xmlText(this.input.value);
    const at = this.input.selectionStart;
    const before = this.before;
    this.before = undefined;
    this.lineHint = undefined;
    this.preferredX = undefined;
    if (this.input.value !== value) {
      this.input.value = value;
      this.input.setSelectionRange(at, at);
    }
    if (value === previous) {
      this.refresh();
      return;
    }
    const change = before?.value === previous ? matchChange(before, value, at, inputType) : changedRange(previous, value);
    this.commit(change);
  }

  private commit(change: TextEdit) {
    const state = this.editing;
    if (!state || ('text' in change && change.start === change.end && !change.text)) return;
    const operation = 'text' in change && this.typing?.offset === change.start ? { ...change, typingStyle: this.typing.style } : change;
    const shape = editObjectText(state.shape, operation);
    state.shape = shape;
    const object = state.group ? replaceNested(state.group.root, state.group.path, shape) : state.cell ? updateCell(state.cell.table, state.cell.position, shape) : shape;
    if (state.cell && object.kind === 'table') state.cell.table = object;
    if (state.group) state.group.root = object;
    state.versions.add(object);
    const draft = state.draft;
    if ('text' in operation && this.typing) this.typing.offset = this.input.selectionEnd;
    if (!draft || 'text' in change) {
      state.draft = false;
      this.host.commit(state.index, object, draft);
    }
    this.refresh();
  }

  private keydown(event: KeyboardEvent) {
    if (!this.editing || this.composition || event.isComposing || event.keyCode === 229) return;
    const control = event.ctrlKey || event.metaKey;
    const key = event.key.toLowerCase();
    if (control && (key === 'z' || key === 'y')) {
      event.preventDefault();
      this.host.history(key === 'y' || event.shiftKey);
      return;
    }
    if (control && !event.altKey && !event.shiftKey && ['b', 'i', 'u'].includes(key)) {
      event.preventDefault();
      const property = key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline';
      const styles = this.formatState()?.runs ?? [];
      this.format({ run: { [property]: !styles.every((style) => style[property]) } });
      return;
    }
    if (event.key === 'Escape') {
      event.preventDefault();
      this.finish();
      this.canvas.focus({ preventScroll: true });
      return;
    }
    if (this.editing.cell && key === 'tab' && !control && !event.altKey) {
      event.preventDefault();
      const { table, position } = this.editing.cell;
      const step = event.shiftKey ? -1 : 1;
      for (let i = position + step; table.cells[i]; i += step) {
        if (!table.cells[i].editableText) continue;
        this.beginCell(this.editing.index, table, i);
        this.input.select();
        return;
      }
      this.finish();
      this.canvas.focus({ preventScroll: true });
      return;
    }
    if (!control && !event.altKey && ['Tab', 'Enter', 'Backspace'].includes(event.key)) {
      const paragraphs = this.formatState()?.paragraphs ?? [];
      const current = paragraphs[0];
      if (event.key === 'Tab' && paragraphs.some(p => p.list)) {
        const indentStep = event.shiftKey ? -1 : 1;
        if (paragraphs.some(p => canIndent(p, indentStep))) {
          event.preventDefault();
          this.format({ paragraph: { indentStep } });
        }
        return;
      }
      const atStart = this.input.selectionStart === 0 || this.input.value[this.input.selectionStart - 1] === '\n';
      if (!this.hasSelection && current?.list && !event.shiftKey &&
          (event.key === 'Enter' && !current.runs.length || event.key === 'Backspace' && atStart)) {
        event.preventDefault();
        this.format({ paragraph: { list: null } });
        return;
      }
    }
    if (event.key === 'Enter' && !control && !event.altKey) {
      event.preventDefault();
      const { start, end, value } = this.inputState();
      this.input.value = value.slice(0, start) + '\n' + value.slice(end);
      this.input.setSelectionRange(start + 1, start + 1);
      this.lineHint = undefined;
      this.preferredX = undefined;
      this.commit({ start, end, text: '\n', softBreak: event.shiftKey });
      return;
    }
    if (!control && !event.altKey && this.moveCaret(event)) return;
    this.lineHint = undefined;
    this.preferredX = undefined;
  }

  private moveCaret(event: KeyboardEvent) {
    const key = event.key;
    if (!['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(key)) return false;
    const layout = this.layout();
    if (!layout) return false;
    const { body, lines } = layout;
    const vertical = body.direction && body.direction !== 'horz';
    const reverse = body.direction === 'vert270';
    if (!vertical && (key === 'ArrowLeft' || key === 'ArrowRight')) return false;
    const { anchor, focus } = this.range();
    const row = this.lineAt(focus, lines);
    if (row === undefined) return false;
    event.preventDefault();
    let next = row;
    let offset: number;
    if (key === 'Home' || key === 'End') {
      this.preferredX = undefined;
      offset = (key === 'Home' ? lines[row].stops[0] : lines[row].stops.at(-1)!).offset;
    } else if (vertical && (key === 'ArrowUp' || key === 'ArrowDown')) {
      this.preferredX = undefined;
      const forward = (key === 'ArrowDown') !== reverse;
      if (!event.shiftKey && anchor !== focus) {
        offset = forward ? Math.max(anchor, focus) : Math.min(anchor, focus);
        next = this.lineAt(offset, lines) ?? row;
      } else {
        offset = focus;
        for (let i = row; lines[i]; i += forward ? 1 : -1) {
          const stops = lines[i].stops;
          const stop = forward ? stops.find(s => s.offset > focus) : stops.slice().reverse().find(s => s.offset < focus);
          if (stop) { offset = stop.offset; next = i; break; }
        }
      }
    } else {
      const previous = vertical ? (key === 'ArrowRight') !== reverse : key === 'ArrowUp';
      next = Math.max(0, Math.min(lines.length - 1, row + (previous ? -1 : 1)));
      this.preferredX ??= stopAt(lines[row], focus).x - lines[row].columnX;
      offset = nearestStop(lines[next], lines[next].columnX + this.preferredX).offset;
    }
    this.setRange(event.shiftKey ? anchor : offset, offset, next);
    return true;
  }

  private previewShape() {
    const state = this.editing!;
    const before = this.composition;
    const value = xmlText(this.input.value);
    if (before && value !== before.value) return editObjectText(state.shape, {
      ...matchChange(before, value, this.input.selectionStart, 'insertCompositionText'), typingStyle: this.typing?.style,
    });
    return state.shape;
  }

  private shapeMatrix(shape: TextShape) {
    const matrix = frameMatrix(shape.frame);
    return this.editing?.group?.matrix.multiply(matrix) ?? matrix;
  }

  private layout() {
    if (!this.editing) return;
    if (this.metrics) return this.metrics;
    const ctx = this.overlay.getContext('2d');
    if (!ctx) return;
    const shape = this.previewShape();
    const bounds = shape.textTransform ?? shape.textBounds ?? shape.frame;
    const matrix = this.shapeMatrix(shape);
    if (shape.textTransform) matrix.multiplySelf(frameMatrix(shape.textTransform));
    else if (shape.textBounds) matrix.translateSelf(shape.textBounds.x, shape.textBounds.y);
    const axes = textAxes(shape.text ?? emptyTextBody, bounds);
    if (axes.transform) matrix.multiplySelf(new DOMMatrix(axes.transform));
    this.metrics = { body: axes.body, bounds: axes.frame, matrix, lines: layoutCarets(ctx, axes.body, axes.frame) };
    return this.metrics;
  }

  private lineAt(offset: number, lines: CaretLine[]) {
    if (this.lineHint !== undefined) {
      const hinted = lines[this.lineHint];
      if (hinted && offset >= hinted.stops[0].offset && offset <= hinted.stops.at(-1)!.offset) return this.lineHint;
    }
    for (let i = lines.length - 1; i >= 0; i--) if (offset >= lines[i].stops[0].offset) return i;
    return lines.length ? 0 : undefined;
  }

  private pick(point: Point) {
    const layout = this.layout();
    if (!layout?.lines.length) return;
    const { x, y } = layout.matrix.inverse().transformPoint({ x: point[0], y: point[1] });
    const line = closestLine(layout.lines, x, y);
    return { offset: nearestStop(layout.lines[line], x).offset, line };
  }

  private point(event: MouseEvent): Point | undefined {
    const size = this.host.size();
    const bounds = this.canvas.getBoundingClientRect();
    if (!size || !bounds.width || !bounds.height) return;
    return [(event.clientX - bounds.left) * size.width / bounds.width, (event.clientY - bounds.top) * size.height / bounds.height];
  }

  private inside(point: Point) {
    const shape = this.editing?.shape;
    if (!shape) return false;
    const local = this.shapeMatrix(shape).inverse().transformPoint({ x: point[0], y: point[1] });
    return local.x >= 0 && local.x <= shape.frame.width && local.y >= 0 && local.y <= shape.frame.height;
  }

  private pointerDown(event: PointerEvent) {
    if (!this.editing || !event.isPrimary || event.button !== 0) return;
    const point = this.point(event);
    if (point && this.editing.cell && !this.composition && !event.ctrlKey && !event.metaKey && !event.shiftKey) {
      const { table, position } = this.editing.cell;
      const next = cellAt(table, point);
      if (next >= 0 && next !== position) {
        event.preventDefault();
        event.stopPropagation();
        this.beginCell(this.editing.index, table, next, point);
        return;
      }
    }
    if (!point || !this.inside(point)) {
      this.finish();
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    if (this.composition) return;
    const next = this.pick(point);
    if (!next) return;
    const anchor = event.shiftKey ? this.range().anchor : next.offset;
    this.preferredX = undefined;
    this.setRange(anchor, next.offset, next.line);
    this.input.focus({ preventScroll: true });
    this.drag = { pointer: event.pointerId, anchor };
    this.canvas.setPointerCapture(event.pointerId);
  }

  private pointerMove(event: PointerEvent) {
    if (event.pointerId !== this.drag?.pointer) return;
    event.stopPropagation();
    const point = this.point(event);
    const next = point && this.pick(point);
    if (next) this.setRange(this.drag.anchor, next.offset, next.line);
  }

  private doubleClick(event: MouseEvent) {
    if (!this.editing || this.composition) return;
    const point = this.point(event);
    if (!point || !this.inside(point)) return;
    event.stopPropagation();
    const next = this.pick(point);
    if (!next) return;
    const word = words.segment(this.input.value).containing(Math.min(next.offset, this.input.value.length - 1));
    if (word) this.setRange(word.index, word.index + word.segment.length, next.line);
  }
}
