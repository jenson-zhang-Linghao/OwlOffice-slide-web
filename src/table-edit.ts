import { t } from './i18n';
import { emptyTextBody } from './edit-session';
import type { Point, Presentation, Shape, SlideObject, Table, TableCell } from './model';
import { rotatePoint } from './object-resize';

export type TableObject = SlideObject & Table;

export function createTable(deck: Presentation, rows: number, columns: number, accent: string): TableObject {
  const width = deck.width * 0.76;
  const height = Math.min(deck.height * 0.78, rows * deck.height * 0.09);
  const frame = { x: (deck.width - width) / 2, y: (deck.height - height) / 2, width, height, rotation: 0, flipX: false, flipY: false };
  const w = width / columns, h = height / rows;
  const size = Math.min(24, h * 0.48, w * 0.5);
  const cells: TableCell[] = [];
  const edges: Table['edges'] = [];
  const stroke = { color: '#B8CBE1', width: 1, cap: 'butt' as const, dash: [] };
  for (let row = 0; row < rows; row++) {
    const style = { ...emptyTextBody.paragraphs[0].style, size, bold: !row, color: row ? '#203048' : '#FFFFFF' };
    for (let column = 0; column < columns; column++) {
      cells.push({ row, column, rowSpan: 1, colSpan: 1, x: column * w, y: row * h, width: w, height: h, editableText: true,
        fill: { kind: 'solid', color: row === 0 ? accent : row % 2 ? '#EFF4FB' : '#FFFFFF' },
        text: { ...emptyTextBody, clip: true, anchor: 'ctr', padding: [h * 0.09, 8, h * 0.09, 8],
          paragraphs: [{ ...emptyTextBody.paragraphs[0], style, defaultStyle: style }] } });
    }
  }
  for (let i = 0; i <= columns; i++) edges.push({ x1: i * w, y1: 0, x2: i * w, y2: height, stroke });
  for (let i = 0; i <= rows; i++) edges.push({ x1: 0, y1: i * h, x2: width, y2: i * h, stroke });
  const borders = (r: number, c: number) => Array.from({ length: r }, () => Array.from({ length: c }, () => ({ stroke })));
  return { kind: 'table', name: t('表格'), frame, cells, edges,
    grid: { rows: Array.from({ length: rows }, () => ({ size: h })), columns: Array.from({ length: columns }, () => ({ size: w })),
      horizontal: borders(rows + 1, columns), vertical: borders(rows, columns + 1) } };
}

export function cellAt(table: Table, point?: Point, includeLocked = false) {
  if (!point) return table.cells.findIndex(cell => cell.editableText);
  const f = table.frame;
  const [dx, dy] = rotatePoint([point[0] - f.x - f.width / 2, point[1] - f.y - f.height / 2], -f.rotation);
  const x = f.width / 2 + (f.flipX ? -dx : dx), y = f.height / 2 + (f.flipY ? -dy : dy);
  return table.cells.findIndex(c => (includeLocked || c.editableText) && x >= c.x && y >= c.y && x < c.x + c.width && y < c.y + c.height);
}

// Use the same text layout, selection, IME and run edits as a shape, in the cell's own frame.
export function cellShape(table: TableObject, index: number): SlideObject & Shape {
  const { frame: f, origin } = table;
  const { x, y, width, height, text, textEdits } = table.cells[index];
  const [dx, dy] = rotatePoint([(x + width / 2 - f.width / 2) * (f.flipX ? -1 : 1),
    (y + height / 2 - f.height / 2) * (f.flipY ? -1 : 1)], f.rotation);
  const frame = { ...f, x: f.x + (f.width - width) / 2 + dx, y: f.y + (f.height - height) / 2 + dy, width, height };
  return { kind: 'shape', frame, origin, geometry: 'rect', editableText: true, text, textEdits };
}

export function updateCell(table: TableObject, index: number, shape: Shape): TableObject {
  const cells = table.cells.slice();
  cells[index] = { ...cells[index], text: shape.text, textEdits: shape.textEdits };
  return { ...table, cells };
}
