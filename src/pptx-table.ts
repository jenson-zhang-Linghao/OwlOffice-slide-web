import { drawingColor, drawingFillNode, readFill, readStroke, themeFont, type Theme } from './drawing';
import type { Frame, Stroke, Table, TableCell, TableGrid, TextStyle } from './model';
import { attr, child, children, emu, isTrue, number, type PptxPackage } from './ooxml';
import { readText } from './pptx-text';

export interface TableStyles { root: Element; part: string }
interface TableContext {
  pack: PptxPackage;
  theme: Theme;
  part: string;
  tableStyles?: TableStyles;
  onUnsupported: () => void;
}

interface CellPosition { node: Element; column: number; row: number; col: number; rows: number; cols: number }
type Side = 'left' | 'right' | 'top' | 'bottom';
const sides = { left: 'lnL', right: 'lnR', top: 'lnT', bottom: 'lnB' } as const;
interface EdgeCandidate { priority: number; stroke?: Stroke }

// PowerPoint's implicit Medium Style 2 – Accent 1 is often referenced by GUID only.
const mediumAccentId = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
const defaultStyle = new DOMParser().parseFromString(`
  <tblStyle>
    <wholeTbl><tcTxStyle><schemeClr val="dk1"/></tcTxStyle><tcStyle>
      <tcBdr>${['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((edge) =>
        `<${edge}><ln w="12700"><solidFill><schemeClr val="lt1"/></solidFill></ln></${edge}>`).join('')}</tcBdr>
      <fill><solidFill><schemeClr val="accent1"><tint val="20000"/></schemeClr></solidFill></fill>
    </tcStyle></wholeTbl>
    <band1H><tcStyle><fill><solidFill><schemeClr val="accent1"><tint val="40000"/></schemeClr></solidFill></fill></tcStyle></band1H>
    <band1V><tcStyle><fill><solidFill><schemeClr val="accent1"><tint val="40000"/></schemeClr></solidFill></fill></tcStyle></band1V>
    <firstRow><tcTxStyle b="on"><schemeClr val="lt1"/></tcTxStyle><tcStyle>
      <tcBdr><bottom><ln w="38100"><solidFill><schemeClr val="lt1"/></solidFill></ln></bottom></tcBdr>
      <fill><solidFill><schemeClr val="accent1"/></solidFill></fill>
    </tcStyle></firstRow>
    <lastRow><tcTxStyle b="on"/><tcStyle/></lastRow>
    <firstCol><tcTxStyle b="on"/><tcStyle/></firstCol>
    <lastCol><tcTxStyle b="on"/><tcStyle/></lastCol>
  </tblStyle>`, 'application/xml').documentElement;

function offsets(sizes: number[], extent: number) {
  const sum = sizes.reduce((total, size) => total + size, 0);
  const ratio = extent > 0 && sum > 0 ? extent / sum : 1;
  const result = [0];
  for (const size of sizes) result.push(result.at(-1)! + Math.max(0, size) * ratio);
  return result;
}

function layersFor(style: Element | undefined, flags: Element | undefined, row: number, col: number, rows: number, cols: number) {
  const enabled = (flag: string) => isTrue(attr(flags, flag));
  const firstRow = row === 0 && enabled('firstRow');
  const lastRow = row === rows - 1 && enabled('lastRow');
  const firstCol = col === 0 && enabled('firstCol');
  const lastCol = col === cols - 1 && enabled('lastCol');
  const rowBand = enabled('bandRow') && !firstRow && !lastRow
    ? `band${(row - Number(enabled('firstRow'))) % 2 + 1}H` : '';
  const colBand = enabled('bandCol') && !firstCol && !lastCol
    ? `band${(col - Number(enabled('firstCol'))) % 2 + 1}V` : '';
  const names = [firstRow && firstCol && 'nwCell', firstRow && lastCol && 'neCell', lastRow && firstCol && 'swCell',
    lastRow && lastCol && 'seCell', firstRow && 'firstRow', lastRow && 'lastRow', firstCol && 'firstCol',
    lastCol && 'lastCol', rowBand, colBand, 'wholeTbl'];
  return names.flatMap((name) => typeof name === 'string' && name ? child(style, name) ?? [] : []);
}

function textDefaults(layers: Element[], theme: Theme): Partial<TextStyle> {
  const style: Partial<TextStyle> = { size: 24, color: '#000' };
  for (const layer of [...layers].reverse()) {
    const text = child(layer, 'tcTxStyle');
    const font = child(text, 'fontRef');
    const reference = attr(font, 'idx');
    const family = reference === 'major' ? 'majorFont' : reference === 'minor' ? 'minorFont' : undefined;
    const color = drawingColor(child(text, 'solidFill') ?? text, theme) ?? drawingColor(font, theme);
    const bold = attr(text, 'b');
    const italic = attr(text, 'i');
    if (family) style.font = themeFont(theme, family, 'latin');
    if (color) style.color = color;
    if (bold && bold !== 'def') style.bold = bold === 'on';
    if (italic && italic !== 'def') style.italic = italic === 'on';
  }
  return style;
}

function border(line: Element | undefined, theme: Theme, priority: number): EdgeCandidate | undefined {
  if (!line) return;
  const fill = drawingFillNode(line);
  const lineStyle = line.localName === 'lnRef' ? line : child(line, 'lnRef');
  const outline = line.localName === 'lnRef' ? undefined : child(line, 'ln') ?? line;
  const stroke = readStroke([outline], lineStyle, theme);
  if (stroke || fill?.localName === 'noFill' || child(outline, 'noFill') || lineStyle) return { stroke, priority };
}

export async function readTable(table: Element, frame: Frame, ctx: TableContext): Promise<Table | undefined> {
  const rows = children(table, 'tr');
  const columns = children(child(table, 'tblGrid'), 'gridCol');
  if (!rows.length || !columns.length) return;
  const rowCount = rows.length;
  const colCount = columns.length;
  const gridX = offsets(columns.map((col) => emu(number(col, 'w'))), frame.width);
  const gridY = offsets(rows.map((row) => emu(number(row, 'h'))), frame.height);
  const flags = child(table, 'tblPr');
  const styleId = (child(flags, 'tableStyleId')?.textContent?.trim() || attr(ctx.tableStyles?.root, 'def'))?.toUpperCase();
  const embedded = children(ctx.tableStyles?.root, 'tblStyle').find((style) => attr(style, 'styleId')?.toUpperCase() === styleId);
  const style = child(flags, 'tableStyle') ?? embedded ?? (styleId === mediumAccentId ? defaultStyle : undefined);
  if (styleId && !style) ctx.onUnsupported();
  const stylePart = embedded ? ctx.tableStyles!.part : ctx.part;
  const owners: (CellPosition | undefined)[][] = rows.map(() => Array(colCount).fill(undefined));
  const raw: (Element | undefined)[][] = rows.map(() => Array(colCount).fill(undefined));
  const origins: CellPosition[] = [];
  for (const [row, element] of rows.entries()) {
    const nodes = children(element, 'tc');
    let col = 0;
    for (const [column, node] of nodes.entries()) {
      const merged = isTrue(attr(node, 'hMerge')) || isTrue(attr(node, 'vMerge'));
      if (nodes.length < colCount && !merged) while (col < colCount && owners[row][col]) col++;
      if (col >= colCount) break;
      raw[row][col] = child(node, 'tcPr');
      if (!merged && !owners[row][col]) {
        const span = (key: string, max: number) => Math.max(1, Math.min(max, Math.trunc(number(node, key, 1))));
        const cell: CellPosition = { node, column, row, col, rows: span('rowSpan', rowCount - row), cols: span('gridSpan', colCount - col) };
        origins.push(cell);
        for (let y = row; y < row + cell.rows; y++) {
          for (let x = col; x < col + cell.cols; x++) owners[y][x] ??= cell;
        }
      }
      col++;
    }
  }
  const tableStyle = origins.map((cell) => layersFor(style, flags, cell.row, cell.col, rowCount, colCount));
  const cellStyle = new Map(origins.map((cell, index) => [cell, tableStyle[index]]));
  const cells = await Promise.all(origins.map(async (cell): Promise<TableCell> => {
    const props = child(cell.node, 'tcPr');
    const layers = cellStyle.get(cell)!;
    const cellLayers = [props, ...layers.map((layer) => child(layer, 'tcStyle'))];
    const layersFill = cellLayers.map((layer, index) => ({ node: drawingFillNode(child(layer, 'fill') ?? layer),
      ref: child(layer, 'fillRef'), part: index ? stylePart : ctx.part })).find((item) => item.node || item.ref);
    const fill = layersFill && await readFill(layersFill.node, layersFill.ref, layersFill.part, ctx);
    const body = child(cell.node, 'txBody') ?? cell.node.ownerDocument.createElementNS(cell.node.namespaceURI, 'a:txBody');
    if (!child(body, 'p')) body.append(cell.node.ownerDocument.createElementNS(cell.node.namespaceURI, 'a:p'));
    const padding = (key: string, defaultValue: number) => emu(number(props, key, defaultValue));
    const text = readText(body, [], [], ctx.theme, { includeEmpty: true, initialStyle: textDefaults(layers, ctx.theme),
      padding: [padding('marT', 45720), padding('marR', 91440), padding('marB', 45720), padding('marL', 91440)],
      anchor: attr(props, 'anchor'), direction: attr(props, 'vert'), clip: true });
    return { row: cell.row, column: cell.col, rowSpan: cell.rows, colSpan: cell.cols,
      source: { row: cell.row, column: cell.column }, editableText: !!text && !body.getElementsByTagNameNS('*', 'fld').length,
      x: gridX[cell.col], y: gridY[cell.row], width: gridX[cell.col + cell.cols] - gridX[cell.col],
      height: gridY[cell.row + cell.rows] - gridY[cell.row], fill, text };
  }));
  const bands = (values: number[]) => values.slice(1).map((value, source) => ({ size: value - values[source], source }));
  const grid: TableGrid = { rows: bands(gridY), columns: bands(gridX),
    incomplete: owners.some(row => row.includes(undefined)) ||
      cells.reduce((area, cell) => area + cell.rowSpan * cell.colSpan, 0) !== rowCount * colCount,
    horizontal: Array.from({ length: rowCount + 1 }, () => Array.from({ length: colCount }, () => ({}))),
    vertical: Array.from({ length: rowCount }, () => Array.from({ length: colCount + 1 }, () => ({}))) };
  const edges: Table['edges'] = [];
  function edgeFor(row: number, col: number, side: Side, inner: boolean) {
    const cell = owners[row]?.[col];
    if (!cell) return;
    const direct = border(child(raw[row][col], sides[side]), ctx.theme, 3)
      ?? border(child(child(cell.node, 'tcPr'), sides[side]), ctx.theme, 2);
    if (direct) return direct;
    for (const layer of cellStyle.get(cell) ?? []) {
      const borders = child(child(layer, 'tcStyle'), 'tcBdr');
      const name = inner ? side === 'top' || side === 'bottom' ? 'insideH' : 'insideV' : side;
      const candidate = border(child(borders, name) ?? child(borders, side), ctx.theme, 1);
      if (candidate) return candidate;
    }
  }
  function choose(a: EdgeCandidate | undefined, b: EdgeCandidate | undefined) {
    if (!a || !b) return (a ?? b)?.stroke;
    if (a.priority !== b.priority) return (a.priority > b.priority ? a : b).stroke;
    return (a.stroke?.width ?? 0) >= (b.stroke?.width ?? 0) ? a.stroke : b.stroke;
  }
  for (let row = 0; row <= rowCount; row++) {
    for (let col = 0; col < colCount; col++) {
      if (owners[row - 1]?.[col] === owners[row]?.[col]) continue;
      const inner = row > 0 && row < rowCount;
      const stroke = choose(edgeFor(row - 1, col, 'bottom', inner), edgeFor(row, col, 'top', inner));
      grid.horizontal[row][col] = { stroke };
      if (stroke) edges.push({ x1: gridX[col], y1: gridY[row], x2: gridX[col + 1], y2: gridY[row], stroke });
    }
  }
  for (let row = 0; row < rowCount; row++) {
    for (let col = 0; col <= colCount; col++) {
      if (owners[row][col - 1] === owners[row][col]) continue;
      const inner = col > 0 && col < colCount;
      const stroke = choose(edgeFor(row, col - 1, 'right', inner), edgeFor(row, col, 'left', inner));
      grid.vertical[row][col] = { stroke };
      if (stroke) edges.push({ x1: gridX[col], y1: gridY[row], x2: gridX[col], y2: gridY[row + 1], stroke });
    }
  }
  const background = child(style, 'tblBg');
  const fill = await readFill(drawingFillNode(child(background, 'fill') ?? background), child(background, 'fillRef'), stylePart, ctx);
  return { kind: 'table', grid, frame: { ...frame, width: gridX.at(-1)!, height: gridY.at(-1)! }, fill, cells, edges };
}
