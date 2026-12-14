import { onLanguageChange, t } from './i18n';
import { editObjectText, objectText } from './edit-session';
import { cssToHex } from './font-colors';
import type { InlineTextEditor } from './inline-text';
import type { Point, Presentation, SlideObject } from './model';
import { unitsPerCm } from './object-format';
import type { ObjectSelector } from './object-selection';
import { cellAt, cellShape, updateCell, type TableObject } from './table-edit';
import { availableTableActions, borderCells, boundsOf, cellRange, changeTable, contains, fillCells, inRange, sizeBands,
  type BorderMode, type CellRange, type TableAction } from './table-grid';

const get = (id: string) => document.getElementById(id)!;
const input = (id: string) => get(id) as HTMLInputElement;
const swatches = ['#FFFFFF', '#E6F1FF', '#D9F2E6', '#FFF0C7', '#FCE0E0', '#233752', '#3266AC', '#18816A', '#DC8424', '#C14B57'];

interface Host {
  selector: ObjectSelector;
  text: InlineTextEditor;
  size: () => Presentation | undefined;
  object: (index: number) => SlideObject | undefined;
  commit: (index: number, table: TableObject) => void;
}

export class TableTools {
  private tab = get('tab-table');
  private overlay = get('cell-selection');
  private panel = get('panel-table');
  private canvas = get('slide') as HTMLCanvasElement;
  private positions = new WeakMap<TableObject, [number, number]>();
  private table?: TableObject;
  private index?: number;
  private anchor = 0;
  private focus = 0;
  private drag?: number;

  constructor(private host: Host) {
    for (const b of this.panel.querySelectorAll<HTMLButtonElement>('[data-table-action]')) {
      b.onclick = () => this.change(b.dataset.tableAction as TableAction);
    }
    for (const b of this.panel.querySelectorAll<HTMLButtonElement>('[data-table-select]')) {
      b.onclick = () => this.expand(b.dataset.tableSelect!);
    }
    for (const b of this.panel.querySelectorAll<HTMLButtonElement>('[data-cell-border]')) {
      b.onclick = () => {
        const mode = b.dataset.cellBorder as BorderMode;
        if (this.table) this.apply(borderCells(this.table, this.range, mode, {
          color: input('cell-line-color').value, width: Number(input('cell-line-width').value) / 0.75, cap: 'butt', dash: [],
        }));
      };
    }
    for (const color of swatches) {
      const b = document.createElement('button');
      b.type = 'button';
      b.dataset.fill = color;
      onLanguageChange(() => { b.title = t('填充 ') + color; });
      b.style.background = color;
      b.onclick = () => this.fill(color);
      get('cell-swatches').append(b);
    }
    for (const axis of ['rows', 'columns'] as const) {
      const field = input(axis === 'rows' ? 'table-height' : 'table-width');
      field.onkeydown = event => {
        if (event.key === 'Escape') field.value = field.defaultValue;
        if (event.key === 'Enter' || event.key === 'Escape') {
          event.preventDefault();
          field.blur();
        }
      };
      field.onchange = () => {
        if (this.table && field.value && field.validity.valid) {
          this.apply(sizeBands(this.table, this.range, axis, field.valueAsNumber * unitsPerCm));
        } else field.value = field.defaultValue;
      };
      get('even-' + axis).onclick = () => {
        if (this.table) this.apply(sizeBands(this.table, this.range, axis));
      };
    }
    input('cell-color').onchange = () => this.fill(input('cell-color').value);
    get('cell-clear').onclick = () => this.fill();
    this.tab.addEventListener('click', () => {
      this.host.text.finish();
      this.draw();
    });
    // Capture only cell gestures. The surrounding resize handles and move edges stay with the object selector.
    get('paper').addEventListener('pointerdown', e => this.start(e), true);
    this.canvas.addEventListener('pointermove', event => {
      if (this.drag !== event.pointerId || !this.table) return;
      const point = this.host.selector.contextTarget(event).point;
      const hit = point ? cellAt(this.table, point, true) : -1;
      if (hit >= 0 && hit !== this.focus) this.select(this.anchor, hit);
    });
    for (const name of ['pointerup', 'pointercancel', 'lostpointercapture'] as const) {
      this.canvas.addEventListener(name, e => { if (this.drag === e.pointerId) this.drag = undefined; });
    }
    this.canvas.addEventListener('keydown', e => this.key(e));
  }

  get position() { return this.focus; }
  private get range() { return cellRange(this.table!, this.anchor, this.focus); }

  private start(event: PointerEvent) {
    if (event.target !== this.canvas || !event.isPrimary || event.button || event.ctrlKey || event.metaKey || event.altKey) return;
    const { selector, text } = this.host;
    if (text.active && !event.shiftKey) return;
    const { index, point } = selector.contextTarget(event);
    if (index < 0 || !point || (event.shiftKey && index !== this.index)) return;
    const table = this.host.object(index);
    if (table?.kind !== 'table') return;
    const hit = cellAt(table, point, true);
    if (hit < 0) return;
    event.preventDefault();
    event.stopPropagation();
    text.finish();
    selector.select(index);
    if (this.panel.hidden) this.tab.click();
    this.select(event.shiftKey ? this.anchor : hit, hit);
    this.canvas.focus({ preventScroll: true });
    this.drag = event.pointerId;
    this.canvas.setPointerCapture(event.pointerId);
  }

  private key(event: KeyboardEvent) {
    const table = this.table;
    if (!table || this.panel.hidden || event.altKey || event.ctrlKey || event.metaKey) return;
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      event.stopPropagation();
      const range = this.range;
      let next = table;
      for (const [i, cell] of table.cells.entries()) {
        if (!cell.editableText || !inRange(range, cell)) continue;
        const shape = cellShape(table, i);
        const end = objectText(shape).length;
        if (end) next = updateCell(next, i, editObjectText(shape, { start: 0, end, text: '' }));
      }
      this.apply(next);
      return;
    }
    const box = boundsOf(table.cells[this.focus]);
    const moves: Record<string, Point> = {
      ArrowLeft: [box.top, box.left - 1], ArrowRight: [box.top, box.right + 1],
      ArrowUp: [box.top - 1, box.left], ArrowDown: [box.bottom + 1, box.left],
    };
    if (!Object.hasOwn(moves, event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    const [row, col] = moves[event.key];
    const hit = table.cells.findIndex(cell => contains(boundsOf(cell), row, col));
    if (hit >= 0) this.select(event.shiftKey ? this.anchor : hit, hit);
  }

  sync(index: number | undefined, object?: SlideObject) {
    const table = object?.kind === 'table' && object.cells.length ? object : undefined;
    this.tab.hidden = !table;
    if (!table && !this.panel.hidden) get('tab-home').click();
    if (this.table !== table) {
      const saved = table && this.positions.get(table);
      const prior = this.index === index && this.table ? [this.anchor, this.focus] : [0, 0];
      this.anchor = saved?.[0] ?? prior[0];
      this.focus = saved?.[1] ?? prior[1];
    }
    this.index = table ? index : undefined;
    this.table = table;
    if (table) this.select(this.anchor, this.focus);
    else this.overlay.hidden = true;
  }

  editing(position?: number) {
    if (this.table && position !== undefined && (position !== this.focus || this.focus !== this.anchor)) this.select(position, position);
  }

  private select(anchor: number, focus: number) {
    const table = this.table;
    if (!table) return;
    this.anchor = table.cells[anchor] ? anchor : 0;
    this.focus = table.cells[focus] ? focus : this.anchor;
    this.positions.set(table, [this.anchor, this.focus]);
    const range = this.range;
    const state = availableTableActions(table, range);
    for (const b of this.panel.querySelectorAll<HTMLButtonElement>('[data-table-action]')) {
      b.disabled = !state[b.dataset.tableAction as TableAction];
    }
    const rows = range.bottom - range.top + 1, cols = range.right - range.left + 1;
    get('cell-range').textContent = rows * cols === 1 ?
      t('第 {0} 行 · 第 {1} 列', range.top + 1, range.left + 1) : t('{0} 行 × {1} 列', rows, cols);
    for (const axis of ['rows', 'columns'] as const) {
      const row = axis === 'rows';
      const bands = table.grid[axis].slice(row ? range.top : range.left, (row ? range.bottom : range.right) + 1);
      const sizes = new Set(bands.map(band => String(Math.round(band.size * 100 / unitsPerCm) / 100)));
      const field = input(row ? 'table-height' : 'table-width');
      field.disabled = !!table.grid.incomplete;
      field.placeholder = sizes.size > 1 ? t('混合') : '';
      field.defaultValue = sizes.size === 1 ? [...sizes][0] : '';
      field.value = field.defaultValue;
      (get('even-' + axis) as HTMLButtonElement).disabled = field.disabled || bands.length < 2;
    }
    const colors = new Set(table.cells.filter(c => inRange(range, c)).map(c => c.fill?.kind === 'solid' ? cssToHex(c.fill.color) : undefined));
    const color = colors.size === 1 ? [...colors][0] : undefined;
    if (color) input('cell-color').value = color;
    for (const b of this.panel.querySelectorAll<HTMLButtonElement>('[data-fill]')) b.setAttribute('aria-pressed', String(color === b.dataset.fill));
    this.draw();
  }

  private expand(kind: string) {
    const table = this.table;
    if (!table) return;
    const range = this.range;
    if (kind !== 'column') { range.left = 0; range.right = table.grid.columns.length - 1; }
    if (kind !== 'row') { range.top = 0; range.bottom = table.grid.rows.length - 1; }
    const at = (row: number, col: number) => table.cells.findIndex(c => contains(boundsOf(c), row, col));
    this.select(at(range.top, range.left), at(range.bottom, range.right));
    this.canvas.focus({ preventScroll: true });
  }

  private fill(color?: string) {
    if (this.table) this.apply(fillCells(this.table, this.range, color));
  }

  private change(action: TableAction) {
    if (!this.table) return;
    const range = this.range;
    const next = changeTable(this.table, range, action);
    const row = Math.min(next.grid.rows.length - 1, action === 'row-after' ? range.bottom + 1 : range.top);
    const col = Math.min(next.grid.columns.length - 1, action === 'column-after' ? range.right + 1 : range.left);
    const position = next.cells.findIndex(c => contains(boundsOf(c), row, col));
    this.apply(next, position);
  }

  private apply(next: TableObject, position?: number) {
    if (next === this.table || this.index === undefined || this.host.object(this.index) !== this.table) return;
    this.positions.set(next, position === undefined ? [this.anchor, this.focus] : [position, position]);
    this.host.commit(this.index, next);
    this.canvas.focus({ preventScroll: true });
  }

  retainsSelection(object?: SlideObject) {
    return !this.panel.hidden && object?.kind === 'table' && this.positions.has(object);
  }

  draw(preview?: SlideObject) {
    const table = preview?.kind === 'table' ? preview : this.table;
    const size = this.host.size();
    this.overlay.hidden = !table || !size || this.panel.hidden;
    if (this.overlay.hidden || !table || !size) return;
    const range: CellRange = this.range;
    const first = table.cells.find(c => contains(boundsOf(c), range.top, range.left));
    const last = table.cells.find(c => contains(boundsOf(c), range.bottom, range.right));
    if (!first || !last) return;
    const { x, y, width, height, rotation, flipX, flipY } = table.frame;
    const sx = this.canvas.clientWidth / size.width, sy = this.canvas.clientHeight / size.height;
    const w = last.x + last.width - first.x, h = last.y + last.height - first.y;
    const dx = (first.x + w / 2 - width / 2) * (flipX ? -1 : 1);
    const dy = (first.y + h / 2 - height / 2) * (flipY ? -1 : 1);
    const cx = x + width / 2 + dx * Math.cos(rotation) - dy * Math.sin(rotation);
    const cy = y + height / 2 + dx * Math.sin(rotation) + dy * Math.cos(rotation);
    Object.assign(this.overlay.style, { left: (cx - w / 2) * sx + 'px', top: (cy - h / 2) * sy + 'px',
      width: w * sx + 'px', height: h * sy + 'px', transform: 'rotate(' + rotation + 'rad)' });
  }
}
