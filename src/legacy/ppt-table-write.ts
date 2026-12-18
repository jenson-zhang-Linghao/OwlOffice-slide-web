import type { Frame, Group, SlideObject, Stroke, TableBand } from '../model';
import type { TableObject } from '../table-edit';
import { ownersOf } from '../table-grid';
import { emptyTextBody } from '../edit-session';
import { atom, concat, longs, words } from './ppt-binary';
import { RecordType as R } from './ppt-records';
import { cellShapes, originalTables, TABLE_FLAGS, TABLE_ROWS } from './ppt-table';

export function boundaries(bands: TableBand[]) {
  // Round cumulative offsets so every adjacent cell shares exactly one edge.
  let total = 0;
  return [0, ...bands.map(band => Math.round((total += band.size) * 6))];
}

function tableProperties(y: number[]) {
  const count = y.length - 1;
  const heights = y.slice(1).map((end, row) => end - y[row]);
  const array = concat([words(count, count, 4), longs(...heights)]);
  return atom(R.TertiaryProperties, concat([words(TABLE_FLAGS), longs(1),
    words(0xc000 | TABLE_ROWS), longs(array.length), array]), 3, 2);
}

export function tableGroup(table: TableObject, original?: TableObject) {
  const source = original?.grid === table.grid && table.origin?.copyPart === undefined && originalTables.get(table.grid);
  if (source && original) {
    const children = source.group.children.map(shape => {
      if (shape.kind !== 'shape') return shape;
      const i = source.positions.get(shape);
      if (i === undefined) return shape;
      const before = original.cells[i], after = table.cells[i];
      if (before.text === after.text && before.fill === after.fill) return shape;
      return { ...shape, fill: after.fill, textEdits: after.textEdits, text: before.text === after.text ? shape.text : after.text };
    });
    return { group: { ...source.group, frame: table.frame, children }, properties: undefined };
  }
  const { grid, frame } = table;
  const x = boundaries(grid.columns), y = boundaries(grid.rows);
  const owners = ownersOf(table);
  const local = (r: number, c: number, bottom: number, right: number): Frame => ({
    x: x[c] / 6, y: y[r] / 6, width: (x[right] - x[c]) / 6, height: (y[bottom] - y[r]) / 6,
    flipX: false, flipY: false, rotation: 0,
  });
  const children: SlideObject[] = table.cells.map(cell => {
    const saved = cell.source && cellShapes.get(cell.source);
    const shape = saved?.shape;
    const previous = shape?.origin;
    const origin = previous && { ...previous, copyPart: table.origin?.copyPart };
    // Borders are rebuilt separately. Retain the cell's native text stream and metadata
    // whenever possible, even if its position or span changed.
    const text = saved && cell.text === saved.text ? shape?.text : cell.text;
    return { kind: 'shape', geometry: 'rect', origin, fill: cell.fill, text: text ?? emptyTextBody,
      textEdits: cell.textEdits, frame: local(cell.row, cell.column, cell.row + cell.rowSpan, cell.column + cell.colSpan) };
  });
  function border(frame: Frame, stroke?: Stroke) {
    children.push({ kind: 'shape', geometry: 'line', frame, stroke });
  }
  // Keep boundaries segmented, including invisible outside borders. Their
  // endpoints preserve column widths even when every row is merged across them.
  grid.horizontal.forEach((row, r) => row.forEach(({ stroke }, c) => {
    if (owners[r - 1]?.[c] !== owners[r]?.[c]) border(local(r, c, r, c + 1), stroke);
  }));
  grid.vertical.forEach((row, r) => row.forEach(({ stroke }, c) => {
    if (owners[r][c - 1] !== owners[r][c]) border(local(r, c, r + 1, c), stroke);
  }));
  const group: Group & SlideObject = { kind: 'group', origin: table.origin, frame, children,
    childFrame: local(0, 0, grid.rows.length, grid.columns.length) };
  return { group, properties: tableProperties(y) };
}
