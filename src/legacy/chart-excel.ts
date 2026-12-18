import JSZip from 'jszip';
import { t } from '../i18n';
import { chartLimits, chartRows } from '../chart-edit';
import { readTheme } from '../drawing';
import type { Chart, Frame } from '../model';
import { attr, child, children, number, relationshipId, relationshipPath, resolvePart } from '../ooxml';
import { readChartRoot } from '../pptx-chart';
import { member } from './zip-member';

const bookPath = 'xl/workbook.xml';
const maxXml = 8 * 1024 * 1024;

function columnName(n: number): string {
  return (n > 26 ? columnName(Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + (n - 1) % 26);
}

// Bind only local single-row or single-column A1 references. A formula,
// external book, named range or union is never evaluated.
export function excelRange(formula: string, length: number) {
  const match = /^=?('(?:[^']|'')+'|[^'!\s]+)!\$?([A-Z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Z]{1,3})\$?([1-9]\d{0,6}))?$/i.exec(formula);
  if (!match || !Number.isInteger(length) || length < 1 || length > chartLimits.categories) return;
  const sheet = match[1].startsWith("'") ? match[1].slice(1, -1).replace(/''/g, "'") : match[1];
  if (!sheet || /[[\]:*?/\\]/.test(sheet)) return;
  const col = (s: string) => Array.from(s.toUpperCase()).reduce((v, c) => v * 26 + c.charCodeAt(0) - 64, 0);
  const x = col(match[2]), y = +match[3], x2 = col(match[4] ?? match[2]), y2 = +(match[5] ?? match[3]);
  if (x2 > 16384 || y2 > 1048576 || x2 < x || y2 < y || (x !== x2 && y !== y2) ||
    x2 - x + y2 - y + 1 !== length) return;
  const addresses = Array.from({ length }, (_, i) => columnName(x === x2 ? x : x + i) + (y === y2 ? y : y + i));
  return { sheet, addresses };
}

async function xml(zip: JSZip, path: string, limit = maxXml) {
  const source = await member(zip, path, limit);
  if (!source || /<!DOCTYPE/i.test(source)) return;
  const doc = new DOMParser().parseFromString(source, 'application/xml');
  if (!doc.querySelector('parsererror')) return doc.documentElement;
}

function element(parent: Element, name: string) {
  return parent.ownerDocument.createElementNS(parent.namespaceURI, parent.prefix ? parent.prefix + ':' + name : name);
}

function updateCell(cell: Element, value: string, numeric: boolean) {
  child(cell, 'v')?.remove();
  child(cell, 'is')?.remove();
  cell.removeAttribute('t');
  if (!value) return;
  const data = element(cell, numeric ? 'v' : 'is');
  if (numeric) data.textContent = value;
  else {
    // Never mutate a shared string. A new string belongs to this cell only.
    cell.setAttribute('t', 'inlineStr');
    const text = element(cell, 't');
    text.textContent = value;
    data.append(text);
  }
  cell.insertBefore(data, child(cell, 'extLst') ?? null);
}

function updatePoint(cache: Element, index: number, value: string, point?: Element) {
  if (!value) return point?.remove();
  if (!point) {
    point = element(cache, 'pt');
    point.setAttribute('idx', String(index));
    point.append(element(point, 'v'));
    const after = children(cache, 'pt').find(p => number(p, 'idx') > index);
    cache.insertBefore(point, after ?? child(cache, 'extLst') ?? null);
  }
  child(point, 'v')!.textContent = value;
}

interface Binding {
  row: number;
  col: number;
  address: string;
  cache: Element;
  index: number;
  point?: Element;
}

function target(rels: Element, path: string, node: Element | undefined, type: string) {
  const id = node && relationshipId(node);
  if (!id) return;
  const link = children(rels, 'Relationship').find(r => attr(r, 'Id') === id);
  if (!attr(link, 'Type')?.endsWith('/' + type) || attr(link, 'TargetMode')?.toLowerCase() === 'external') return;
  return resolvePart(path, attr(link, 'Target') ?? '');
}

async function chartSheetTarget(zip: JSZip, path: string) {
  const sheet = await xml(zip, path, 512 * 1024);
  const rels = await xml(zip, relationshipPath(path), 128 * 1024);
  if (!sheet || !rels || child(sheet, 'sheetProtection')) return;
  const drawing = target(rels, path, child(sheet, 'drawing'), 'drawing');
  if (!drawing?.startsWith('xl/drawings/')) return;
  const root = await xml(zip, drawing, 512 * 1024);
  const links = await xml(zip, relationshipPath(drawing), 128 * 1024);
  const refs = root?.getElementsByTagNameNS('*', 'chart');
  if (links && refs?.length === 1) return target(links, drawing, refs[0], 'chart');
}

// A workbook embedded as a spreadsheet can have charts on unrelated sheets.
// Only surface an explicit Excel chart object or the active chart sheet.
export async function readExcelChart(bytes: Uint8Array, frame: Frame, chartObject: boolean) {
  const zip = await JSZip.loadAsync(bytes);
  const names = Object.keys(zip.files);
  const charts = names.filter(path => /^xl\/charts\/chart\d+\.xml$/i.test(path));
  if (charts.length !== 1 || names.length > 2048 ||
    names.some(path => /^(?:_xmlsignatures\/|xl\/(?:externalLinks\/|vbaProject|charts\/chartEx))/i.test(path))) return;
  const book = await xml(zip, bookPath, 512 * 1024);
  const rels = await xml(zip, 'xl/_rels/workbook.xml.rels', 512 * 1024);
  if (!book || !rels || child(book, 'workbookProtection') || child(book, 'externalReferences')) return;
  const sheets = children(child(book, 'sheets'), 'sheet');
  const active = sheets[number(child(child(book, 'bookViews'), 'workbookView'), 'activeTab')];
  const chartSheet = target(rels, bookPath, active, 'chartsheet');
  if (!active || (!chartObject && !chartSheet)) return;
  if (chartSheet && await chartSheetTarget(zip, chartSheet) !== charts[0]) return;
  const root = await xml(zip, charts[0], 2 * 1024 * 1024);
  if (!root || root.localName !== 'chartSpace' || child(root, 'externalData') || child(root, 'protection')) return;
  const themePath = 'xl/theme/theme1.xml';
  const themeRoot = await xml(zip, themePath, 1024 * 1024);
  const theme = readTheme(themeRoot ? [{ root: themeRoot, part: themePath }] : [], undefined, undefined);
  const plot = child(child(root, 'chart'), 'plotArea');
  const series = Array.from(plot?.getElementsByTagNameNS('*', 'ser') ?? []);
  if (!series.length || series.length > chartLimits.series) return;
  const chart = readChartRoot(root, frame, theme, () => {});
  if (!chart || chart.editRestriction || chart.series.length !== series.length) return;
  const rows = chartRows(chart);
  const locked = rows.map(row => row.map(() => false));
  const bindings: Binding[] = [];
  const addresses = new Map<string, string>();
  let sheetName: string | undefined;
  for (const [i, s] of series.entries()) {
    for (const field of ['tx', 'cat', 'val']) {
      const numeric = field === 'val', name = field === 'tx';
      const source = child(s, field);
      const ref = child(source, numeric ? 'numRef' : 'strRef');
      if (name && !ref) {
        locked[0][i + 1] = true;
        continue;
      }
      const cache = child(ref, numeric ? 'numCache' : 'strCache');
      const count = name ? 1 : chart.categories.length;
      const range = excelRange(child(ref, 'f')?.textContent ?? '', count);
      if (!range || !cache || number(child(cache, 'ptCount'), 'val') !== count) return;
      sheetName ??= range.sheet;
      if (sheetName !== range.sheet) return;
      const points = new Map<number, Element>();
      for (const p of children(cache, 'pt')) {
        const idx = number(p, 'idx', -1);
        if (!Number.isInteger(idx) || idx < 0 || idx >= count || points.has(idx) || !child(p, 'v')) return;
        points.set(idx, p);
      }
      for (const [index, address] of range.addresses.entries()) {
        const row = name ? 0 : index + 1, col = field === 'cat' ? 0 : i + 1;
        const point = points.get(index), value = child(point, 'v')?.textContent ?? '';
        const key = row + ':' + col;
        if ((addresses.has(address) && addresses.get(address) !== key) ||
          (field === 'cat' && i && addresses.get(address) !== key) ||
          (numeric && value ? !Number.isFinite(+value) || String(+value) !== rows[row][col] : value !== rows[row][col])) return;
        addresses.set(address, key);
        bindings.push({ row, col, address, cache, index, point });
      }
    }
  }
  const sheet = sheets.find(s => attr(s, 'name') === sheetName);
  const path = target(rels, bookPath, sheet, 'worksheet');
  if (!path?.startsWith('xl/worksheets/')) return;
  const table = await xml(zip, path);
  if (!table || child(table, 'sheetProtection') || child(table, 'mergeCells') ||
    Array.from(table.getElementsByTagNameNS('*', 'f')).some(f => ['array', 'dataTable'].includes(attr(f, 't') ?? ''))) return;
  const cells = new Map<string, Element>();
  for (const cell of table.getElementsByTagNameNS('*', 'c')) {
    const address = attr(cell, 'r');
    if (!address || !addresses.has(address)) continue;
    if (cells.has(address)) return;
    cells.set(address, cell);
  }
  const strings = await xml(zip, 'xl/sharedStrings.xml');
  if (!strings && zip.file('xl/sharedStrings.xml')) return;
  const shared = children(strings, 'si');
  for (const { address, row, col } of bindings) {
    const cell = cells.get(address);
    const value = rows[row][col];
    const raw = child(cell, 'v')?.textContent ?? '';
    const type = attr(cell, 't') ?? 'n';
    if (!cell && value) return;
    if (!cell || child(cell, 'f') || attr(cell, 'cm') || attr(cell, 'vm')) locked[row][col] = true;
    if (row && col) {
      if (type !== 'n' || (raw === '' ? value !== '' : !Number.isFinite(+raw) || String(+raw) !== value)) return;
    } else {
      if (type === 's' && !/^\d+$/.test(raw)) return;
      const str = type === 's' ? shared[+raw] : child(cell, 'is');
      if ((type === 'str' ? raw : child(str, 't')?.textContent) !== value) return;
    }
  }

  function save(part: string, node: Element, limit = maxXml) {
    const data = new TextEncoder().encode(new XMLSerializer().serializeToString(node));
    if (data.length > limit) throw new Error(t('图表数据超出编辑范围。'));
    zip.file(part, data, { createFolders: false });
  }
  const update = async (next: Chart) => {
    if (next.type !== chart.type || next.horizontal !== chart.horizontal ||
      next.categories.length !== chart.categories.length || next.series.length !== chart.series.length ||
      next.series.some(s => s.values.length !== chart.categories.length || s.values.some(v => v !== null && !Number.isFinite(v)))) return;
    const values = chartRows(next);
    if (locked.some((line, r) => line.some((fixed, c) => fixed && values[r][c] !== rows[r][c]))) return;
    let changed = false, changedShared = false;
    for (const { row, col, address, cache, index, point } of bindings) {
      const value = values[row][col];
      if (value === rows[row][col]) continue;
      const cell = cells.get(address)!;
      changedShared ||= attr(cell, 't') === 's';
      updateCell(cell, value, !!row && !!col);
      updatePoint(cache, index, value, point);
      changed = true;
    }
    if (!changed) return bytes;
    if (changedShared && strings) {
      strings.removeAttribute('count');
      strings.removeAttribute('uniqueCount');
      save('xl/sharedStrings.xml', strings);
    }
    const calc = child(book, 'calcPr');
    if (calc && attr(calc, 'calcMode') !== 'manual' && attr(calc, 'fullCalcOnLoad') !== '1') {
      calc.setAttribute('fullCalcOnLoad', '1');
      save(bookPath, book, 512 * 1024);
    }
    save(path, table);
    save(charts[0], root, 2 * 1024 * 1024);
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  };
  return { chart, locked, update };
}
