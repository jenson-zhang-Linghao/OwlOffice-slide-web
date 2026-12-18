import type { Stroke, Table, TableBand, TableBorder, TableCell, TableGrid } from './model';
import { rotatePoint } from './object-resize';
import type { TableObject } from './table-edit';

export interface CellRange { top: number; bottom: number; left: number; right: number }
export type TableAction = 'row-before' | 'row-after' | 'column-before' | 'column-after' | 'delete-row' | 'delete-column' | 'merge' | 'split';
export type BorderMode = 'all' | 'outside' | 'inside' | 'none' | 'top' | 'bottom' | 'left' | 'right';

export const boundsOf = (c: TableCell): CellRange => ({
  top: c.row, bottom: c.row + c.rowSpan - 1, left: c.column, right: c.column + c.colSpan - 1,
});
export const contains = (range: CellRange, row: number, col: number) =>
  row >= range.top && row <= range.bottom && col >= range.left && col <= range.right;
export const inRange = (range: CellRange, cell: TableCell) => contains(range, cell.row, cell.column);

export function cellRange(table: Table, start: number, end: number): CellRange {
  const range = boundsOf(table.cells[start]);
  const expand = (cell: TableCell) => {
    const { top, bottom, left, right } = boundsOf(cell);
    if (top >= range.top && bottom <= range.bottom && left >= range.left && right <= range.right) return false;
    range.top = Math.min(range.top, top);
    range.left = Math.min(range.left, left);
    range.bottom = Math.max(range.bottom, bottom);
    range.right = Math.max(range.right, right);
    return true;
  };
  expand(table.cells[end]);
  // A rectangular selection must never cut through any existing merge.
  let changed = true;
  while (changed) {
    changed = false;
    for (const c of table.cells) {
      if (c.row <= range.bottom && c.row + c.rowSpan > range.top && c.column <= range.right &&
        c.column + c.colSpan > range.left && expand(c)) changed = true;
    }
  }
  return range;
}

export function ownersOf(table: Table) {
  const grid = table.grid.rows.map(() => new Array<TableCell>(table.grid.columns.length));
  for (const c of table.cells) {
    for (let r = c.row; r < c.row + c.rowSpan; r++) grid[r].fill(c, c.column, c.column + c.colSpan);
  }
  return grid;
}

function offsets(bands: TableBand[]) {
  const result = [0];
  for (const band of bands) result.push(result.at(-1)! + band.size);
  return result;
}

export function layoutTable(table: TableObject, grid: TableGrid, cells: TableCell[]) {
  const x = offsets(grid.columns), y = offsets(grid.rows);
  const placed = cells.map(cell => ({ ...cell, x: x[cell.column], y: y[cell.row],
    width: x[cell.column + cell.colSpan] - x[cell.column], height: y[cell.row + cell.rowSpan] - y[cell.row] }))
    .sort((a, b) => a.row - b.row || a.column - b.column);
  const edges: Table['edges'] = [];
  const result = { ...table, grid, cells: placed, edges };
  const owners = ownersOf(result);
  grid.horizontal.forEach((row, r) => row.forEach(({ stroke }, c) => {
    if (stroke && owners[r - 1]?.[c] !== owners[r]?.[c]) {
      edges.push({ x1: x[c], x2: x[c + 1], y1: y[r], y2: y[r], stroke });
    }
  }));
  grid.vertical.forEach((row, r) => row.forEach(({ stroke }, c) => {
    if (stroke && owners[r][c - 1] !== owners[r][c]) {
      edges.push({ x1: x[c], x2: x[c], y1: y[r], y2: y[r + 1], stroke });
    }
  }));
  return result;
}

function blank(cell: TableCell, row: number, column: number): TableCell {
  const paragraph = cell.text?.paragraphs[0];
  return { row, column, rowSpan: 1, colSpan: 1, x: 0, y: 0, width: 0, height: 0, editableText: true,
    fill: cell.fill?.kind === 'solid' ? cell.fill : undefined,
    text: cell.text && paragraph && { ...cell.text, paragraphs: [{ ...paragraph, runs: [], list: undefined, bullet: undefined }] } };
}

export function availableTableActions(table: Table, range: CellRange): Record<TableAction, boolean> {
  if (table.grid.incomplete) return {
    'row-before': false, 'row-after': false, 'column-before': false, 'column-after': false,
    'delete-row': false, 'delete-column': false, merge: false, split: false,
  };
  const chosen = table.cells.filter(c => inRange(range, c));
  const { rows, columns } = table.grid;
  return {
    'row-before': true, 'row-after': true, 'column-before': true, 'column-after': true,
    'delete-row': range.bottom - range.top + 1 < rows.length,
    'delete-column': range.right - range.left + 1 < columns.length,
    merge: chosen.length > 1 && chosen.every(c => c.editableText),
    split: chosen.some(c => c.rowSpan > 1 || c.colSpan > 1),
  };
}

function cloneGrid(grid: TableGrid): TableGrid {
  return { ...grid, rows: grid.rows.slice(), columns: grid.columns.slice(),
    horizontal: grid.horizontal.map(row => row.slice()), vertical: grid.vertical.map(row => row.slice()) };
}

export function changeTable(table: TableObject, range: CellRange, action: TableAction): TableObject {
  if (!availableTableActions(table, range)[action]) return table;
  const grid = cloneGrid(table.grid);
  grid.structural = true;
  if (action === 'merge') {
    const chosen = table.cells.filter(c => inRange(range, c));
    const first = chosen[0];
    const content = chosen.filter(c => c.text?.paragraphs.some(p => p.runs.some(run => run.text.length)));
    const mergedFrom = content.length ? content : [first];
    const unchanged = mergedFrom.length === 1 && mergedFrom[0] === first;
    const merged = { ...first, ...(unchanged ? {} : { mergedFrom, textEdits: undefined,
      text: { ...first.text!, paragraphs: mergedFrom.flatMap(c => c.text!.paragraphs) } }),
      rowSpan: range.bottom - range.top + 1, colSpan: range.right - range.left + 1 };
    return layoutTable(table, grid, [...table.cells.filter(c => !inRange(range, c)), merged]);
  }
  if (action === 'split') {
    const cells = table.cells.flatMap(c => {
      if (!inRange(range, c) || (c.rowSpan === 1 && c.colSpan === 1)) return [c];
      const result: TableCell[] = [{ ...c, rowSpan: 1, colSpan: 1 }];
      for (let r = c.row; r < c.row + c.rowSpan; r++) for (let col = c.column; col < c.column + c.colSpan; col++) {
        if (r !== c.row || col !== c.column) result.push(blank(c, r, col));
        if (r !== c.row) grid.horizontal[r][col] = { ...grid.horizontal[c.row][col], edited: true };
        if (col !== c.column) grid.vertical[r][col] = { ...grid.vertical[r][c.column], edited: true };
      }
      return result;
    });
    return layoutTable(table, grid, cells);
  }

  const row = action.includes('row');
  const axis = row ? 'row' : 'column';
  const span = row ? 'rowSpan' : 'colSpan';
  const bands = row ? grid.rows : grid.columns;
  const start = row ? range.top : range.left;
  const end = row ? range.bottom : range.right;
  const remove = action.startsWith('delete');
  const at = action.endsWith('after') ? end + 1 : start;
  const count = remove ? end - start + 1 : 0;
  const ref = action.endsWith('after') ? end : start;
  const change = <T>(values: T[], added: T) => values.splice(at, count, ...(remove ? [] : [added]));
  change(bands, { size: bands[ref].size });
  const factor = (row ? table.frame.height : table.frame.width) / bands.reduce((sum, b) => sum + b.size, 0);
  for (const [i, band] of bands.entries()) bands[i] = { ...band, size: band.size * factor };
  for (const matrix of [grid.horizontal, grid.vertical]) {
    if (row) change(matrix, matrix[ref].slice());
    else for (const values of matrix) change(values, values[ref]);
  }
  const cells: TableCell[] = [];
  for (const cell of table.cells) {
    const pos = cell[axis];
    if (remove) {
      const overlap = Math.max(0, Math.min(pos + cell[span], end + 1) - Math.max(pos, start));
      if (overlap === cell[span]) continue;
      cells.push({ ...cell, [axis]: pos < at ? pos : Math.max(at, pos - count), [span]: cell[span] - overlap });
    } else if (pos >= at) cells.push({ ...cell, [axis]: pos + 1 });
    else if (pos + cell[span] > at) cells.push({ ...cell, [span]: cell[span] + 1 });
    else cells.push(cell);
  }
  if (!remove) {
    const old = ownersOf(table);
    const owners = ownersOf({ ...table, grid, cells });
    for (let i = 0; i < (row ? grid.columns.length : grid.rows.length); i++) {
      const r = row ? at : i, c = row ? i : at;
      if (!owners[r][c]) cells.push(blank(row ? old[ref][c] : old[r][ref], r, c));
    }
  }
  return layoutTable(table, grid, cells);
}

// Change only selected bands. Keep the local top-left corner fixed, even on a rotated table.
export function sizeBands(table: TableObject, range: CellRange, axis: 'rows' | 'columns', value?: number) {
  if (table.grid.incomplete) return table;
  const rows = axis === 'rows';
  const start = rows ? range.top : range.left;
  const end = rows ? range.bottom : range.right;
  const bands = table.grid[axis];
  const total = bands.slice(start, end + 1).reduce((sum, band) => sum + band.size, 0);
  const size = value ?? total / (end - start + 1);
  if (!Number.isFinite(size) || size <= 0 || bands.slice(start, end + 1).every(b => Math.abs(b.size - size) < 1e-6)) return table;
  const delta = size * (end - start + 1) - total;
  const grid = { ...table.grid, structural: true, [axis]: bands.map((band, i) =>
    i < start || i > end ? band : { ...band, size }) };
  const frame = { ...table.frame };
  const dw = rows ? 0 : delta, dh = rows ? delta : 0;
  const [dx, dy] = rotatePoint([dw * (frame.flipX ? -0.5 : 0.5), dh * (frame.flipY ? -0.5 : 0.5)], frame.rotation);
  frame.x += dx - dw / 2;
  frame.y += dy - dh / 2;
  frame.width += dw;
  frame.height += dh;
  return layoutTable({ ...table, frame }, grid, table.cells);
}

export function fillCells(table: TableObject, range: CellRange, color?: string): TableObject {
  return { ...table, cells: table.cells.map(c => inRange(range, c)
    ? { ...c, fillChanged: true, fill: color ? { kind: 'solid', color } : undefined } : c) };
}

export function borderCells(table: TableObject, range: CellRange, mode: BorderMode, stroke: Stroke): TableObject {
  const grid = cloneGrid(table.grid);
  const owners = ownersOf(table);
  const line: TableBorder = { stroke: mode === 'none' ? undefined : stroke, edited: true };
  const use = (edge: BorderMode) => mode === 'none' || mode === 'all' || edge === mode || (mode === 'outside' && edge !== 'inside');
  const { top, bottom, left, right } = range;
  for (let r = top; r <= bottom + 1; r++) for (let c = left; c <= right; c++) {
    if (owners[r - 1]?.[c] !== owners[r]?.[c] && use(r === top ? 'top' : r === bottom + 1 ? 'bottom' : 'inside')) grid.horizontal[r][c] = line;
  }
  for (let r = top; r <= bottom; r++) for (let c = left; c <= right + 1; c++) {
    if (owners[r][c - 1] !== owners[r][c] && use(c === left ? 'left' : c === right + 1 ? 'right' : 'inside')) grid.vertical[r][c] = line;
  }
  grid.borderChanged = true;
  return layoutTable(table, grid, table.cells);
}
