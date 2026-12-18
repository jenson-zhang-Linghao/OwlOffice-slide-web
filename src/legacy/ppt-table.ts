import { t } from '../i18n';
import type { Group, Shape, SlideObject, TableBorder, TableCell, TableGrid } from '../model';
import { layoutTable } from '../table-grid';
import { binaryView } from './compound-file';
import { complexProperties } from './ppt-geometry';
import type { PptRecord } from './ppt-records';

export const TABLE_FLAGS = 0x39f;
export const TABLE_ROWS = 0x3a0;

// Cell coordinates survive row/column edits via TableCell.source. Newly inserted cells
// have no source, so they cannot accidentally inherit a neighbor's action or shape ID.
export const cellShapes = new WeakMap<NonNullable<TableCell['source']>, { shape: Shape & SlideObject; text: TableCell['text'] }>();

// Text and fill edits keep the grid identity. Retain the source shapes for
// those edits so unchanged cells, line metadata and shape IDs survive.
export const originalTables = new WeakMap<TableGrid, { group: Group; positions: Map<Shape, number> }>();

// Coordinates in a PPT table are relative to the group's child coordinate
// system. Keep integer master units until the full set of boundaries is known.
const unit = (px: number) => Math.round(px * 6);

function rowBreaks(properties: PptRecord, top: number, bottom: number) {
  const bytes = complexProperties(properties).get(TABLE_ROWS);
  if (!bytes || bytes.length < 6) return [];
  const view = binaryView(bytes);
  const count = view.getUint16(0, true);
  if (view.getUint16(4, true) !== 4 || bytes.length < 6 + count * 4) return [];
  let y = top;
  const positions: number[] = [];
  for (let i = 0; i < count; i++) {
    const height = view.getInt32(6 + i * 4, true);
    if (height <= 0) return [];
    y += height;
    if (i < count - 1) positions.push(y);
  }
  return Math.abs(y - bottom) <= 1 ? positions : [];
}

function bands(points: number[], extent: number) {
  const scale = extent / (points.at(-1)! - points[0]);
  return points.slice(1).map((end, i) => ({ size: (end - points[i]) * scale }));
}

function borders(rows: number, columns: number): TableBorder[][] {
  return Array.from({ length: rows }, () => Array.from({ length: columns }, () => ({})));
}

// A native OfficeArt table is a marked group of cell rectangles and grid
// lines. Leave incomplete or irregular groups intact rather than discarding art.
export function readTableGroup(group: Group & SlideObject, properties: PptRecord) {
  const view = binaryView(properties.bytes);
  if (properties.instance * 6 > view.byteLength) return;
  let marked = false;
  for (let at = 0; at < properties.instance * 6; at += 6) {
    if (view.getUint16(at, true) === TABLE_FLAGS && (view.getUint32(at + 2, true) & 1)) marked = true;
  }
  if (!marked || !group.frame.width || !group.frame.height) return;
  const xs = new Set<number>(), ys = new Set<number>();
  const rectangles: Shape[] = [], lines: Shape[] = [];
  for (const obj of group.children) {
    if (obj.kind !== 'shape' || obj.frame.rotation || obj.paths?.length) return;
    const { x, y, width, height } = obj.frame;
    if (obj.geometry === 'rect' && width && height) rectangles.push(obj);
    else if ((obj.geometry === 'line' || obj.geometry === 'straightConnector1') && (!width || !height)) lines.push(obj);
    else return;
    xs.add(unit(x)).add(unit(x + width));
    ys.add(unit(y)).add(unit(y + height));
  }
  if (!rectangles.length || xs.size < 2 || ys.size < 2) return;
  const { childFrame, frame } = group;
  const left = unit(childFrame.x), top = unit(childFrame.y);
  const right = unit(childFrame.x + childFrame.width), bottom = unit(childFrame.y + childFrame.height);
  const breaks = rowBreaks(properties, top, bottom);
  if (ys.size < breaks.length + 2) for (const y of breaks) ys.add(y);
  const x = [...xs].sort((a, b) => a - b), y = [...ys].sort((a, b) => a - b);
  if (Math.abs(x[0] - left) > 1 || Math.abs(x.at(-1)! - right) > 1 ||
      Math.abs(y[0] - top) > 1 || Math.abs(y.at(-1)! - bottom) > 1) return;
  const rows = y.length - 1, columns = x.length - 1;
  // A malformed group can have many independent x/y coordinates.
  if (rows * columns > 65536) return;
  const xIndex = new Map(x.map((v, i) => [v, i])), yIndex = new Map(y.map((v, i) => [v, i]));
  const indices = ({ frame: f }: Shape) => ({
    left: xIndex.get(unit(f.x))!, right: xIndex.get(unit(f.x + f.width))!,
    top: yIndex.get(unit(f.y))!, bottom: yIndex.get(unit(f.y + f.height))!,
  });
  const occupied = new Uint8Array(rows * columns);
  const horizontal = borders(rows + 1, columns), vertical = borders(rows, columns + 1);
  const cells: TableCell[] = [];
  const locations = new Map<Shape, number>();
  for (const rect of rectangles) {
    const b = indices(rect);
    if (b.bottom <= b.top || b.right <= b.left) return;
    for (let r = b.top; r < b.bottom; r++) {
      for (let c = b.left; c < b.right; c++) {
        const i = r * columns + c;
        if (occupied[i]) return;
        occupied[i] = 1;
      }
      if (rect.stroke) vertical[r][b.left] = vertical[r][b.right] = { stroke: rect.stroke };
    }
    if (rect.stroke) for (let c = b.left; c < b.right; c++)
      horizontal[b.top][c] = horizontal[b.bottom][c] = { stroke: rect.stroke };
    locations.set(rect, b.top * columns + b.left);
    const source = { row: b.top, column: b.left };
    const text = rect.text && { ...rect.text, clip: true };
    cellShapes.set(source, { shape: rect, text });
    cells.push({ source, x: 0, y: 0, width: 0, height: 0, ...source,
      rowSpan: b.bottom - b.top, colSpan: b.right - b.left, fill: rect.fill, editableText: rect.editableText,
      text });
  }
  if (occupied.includes(0)) return;
  for (const line of lines) {
    const b = indices(line);
    for (let c = b.left; c < b.right; c++) horizontal[b.top][c] = { stroke: line.stroke };
    for (let r = b.top; r < b.bottom; r++) vertical[r][b.left] = { stroke: line.stroke };
  }
  const grid = { rows: bands(y, frame.height), columns: bands(x, frame.width), horizontal, vertical };
  const table = layoutTable({ kind: 'table', name: t('表格'), origin: group.origin, frame, grid, cells, edges: [] }, grid, cells);
  const order = new Map(table.cells.map((c, i) => [c.row * columns + c.column, i]));
  const positions = new Map(rectangles.map(rect => [rect, order.get(locations.get(rect)!)!]));
  originalTables.set(grid, { group, positions });
  return table;
}
