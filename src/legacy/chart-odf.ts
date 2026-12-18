import { member } from './zip-member';
import JSZip from 'jszip';
import { chartLimits, createChart } from '../chart-edit';
import type { Chart, Frame } from '../model';

export const chartMime = 'application/vnd.oasis.opendocument.chart';
const ns = (name: string) => 'urn:oasis:names:tc:opendocument:xmlns:' + name + ':1.0';
const attr = (node: Element | undefined, key: string, prefix = 'chart') => node?.getAttributeNS(ns(prefix), key) ?? '';
const all = (node: Element | Document, key: string, prefix = 'chart') => Array.from(node.getElementsByTagNameNS(ns(prefix), key));
const child = (node: Element, key: string) => all(node, key)[0];
const getColor = (s: string) => /^#[\da-f]{6}$/i.test(s) ? s.toUpperCase() : undefined;
const limit = 8 * 1024 * 1024;

function readRows(table: Element) {
  const rows: string[][] = [];
  for (const row of all(table, 'table-row', 'table')) {
    const cells: string[] = [];
    for (const cell of all(row, 'table-cell', 'table')) {
      const count = Number(attr(cell, 'number-columns-repeated', 'table') || 1);
      if (!Number.isInteger(count) || count < 1 || cells.length + count > chartLimits.series + 1) return;
      const value = attr(cell, 'value', 'office') || cell.textContent || '';
      for (let i = 0; i < count; i++) cells.push(value);
    }
    const count = Number(attr(row, 'number-rows-repeated', 'table') || 1);
    if (!Number.isInteger(count) || count < 1 || rows.length + count > chartLimits.categories + 1) return;
    for (let i = 0; i < count; i++) rows.push(cells);
  }
  return rows;
}

// Only import self-contained chart documents with a local data table.
// Never follow external workbook references or load embedded application code.
export async function readChartPackage(data: Uint8Array, frame: Frame): Promise<Chart | undefined> {
  const zip = await JSZip.loadAsync(data);
  if (await member(zip, 'mimetype', 128) !== chartMime) return;
  const content = await member(zip, 'content.xml', limit);
  if (!content || /<!DOCTYPE/i.test(content)) return;
  const doc = new DOMParser().parseFromString(content, 'application/xml');
  const root = all(doc, 'chart')[0];
  if (!root || doc.querySelector('parsererror')) return;
  const plot = child(root, 'plot-area'), table = all(root, 'table', 'table')[0];
  if (!plot || !table) return;
  const kind = attr(root, 'class').split(':').pop();
  const type = kind === 'ring' ? 'doughnut' : kind === 'circle' ? 'pie' : kind;
  if (type !== 'bar' && type !== 'line' && type !== 'pie' && type !== 'doughnut') return;
  const pie = type === 'pie' || type === 'doughnut';
  const items = all(plot, 'series');
  const rows = readRows(table);
  if (!rows || rows.length < 2 || !items.length || items.length > chartLimits.series ||
    (pie && items.length !== 1) || rows[0].length !== items.length + 1) return;
  const styles = new Map(all(doc, 'style', 'style').map(s => [attr(s, 'name', 'style'), s]));
  function prop(node: Element | undefined, key: string, prefix = 'chart') {
    const style = styles.get(attr(node, 'style-name'));
    const element = prefix === 'chart' ? 'chart-properties' : prefix === 'xsl-fo-compatible' ? 'text-properties' : 'graphic-properties';
    return style ? attr(all(style, element, 'style')[0], key, prefix) : '';
  }
  const fill = (node?: Element) => getColor(prop(node, 'fill-color', 'drawing'));
  const base = createChart(frame);
  const values = rows.slice(1);
  const chart: Chart = { ...base, frame, type, series: [], title: child(root, 'title')?.textContent || undefined,
    categories: values.map(row => row[0] ?? ''), horizontal: type === 'bar' && prop(plot, 'vertical') === 'true',
    grouping: prop(plot, 'percentage') === 'true' ? 'percentStacked' : prop(plot, 'stacked') === 'true' ? 'stacked' : 'clustered',
    varyColors: pie, background: prop(root, 'fill', 'drawing') === 'none' ? undefined : fill(root) ?? base.background,
    textColor: getColor(prop(child(root, 'title'), 'color', 'xsl-fo-compatible')) ?? base.textColor,
    gaps: prop(plot, 'treat-empty-cells') === 'use-zero' ? 'zero' : prop(plot, 'treat-empty-cells') === 'ignore' ? 'span' : 'gap' };
  const legend = attr(child(root, 'legend'), 'legend-position');
  chart.legend = new Map<string, Chart['legend']>([['top', 't'], ['bottom', 'b'], ['start', 'l'], ['end', 'r'], ['top-end', 'tr']]).get(legend);
  const angle = Number(prop(plot, 'angle-offset')), hole = parseFloat(prop(plot, 'hole-size'));
  if (Number.isFinite(angle)) chart.firstSliceAngle = angle;
  if (hole >= 10 && hole <= 90) chart.holeSize = hole / 100;
  const label = prop(items[0], 'data-label-number');
  if (prop(items[0], 'data-label-text') === 'true') chart.dataLabels = 'category';
  else if (label === 'value' || label === 'percentage') chart.dataLabels = label === 'value' ? 'value' : 'percent';
  for (const axis of all(plot, 'axis')) {
    const category = attr(axis, 'dimension') === 'x';
    const target = category ? chart.categoryAxis : chart.valueAxis;
    target.visible = prop(axis, 'stroke', 'drawing') !== 'none';
    target.labels = prop(axis, 'display-label') !== 'false';
    target.reversed = prop(axis, 'reverse-direction') === 'true';
    if (category) chart.categoryAxis.between = type === 'bar';
    else {
      chart.valueAxis.grid = !!child(axis, 'grid');
      for (const [name, key] of [['minimum', 'min'], ['maximum', 'max'], ['interval-major', 'majorUnit']] as const) {
        const value = prop(axis, name);
        if (value && Number.isFinite(+value) && (key !== 'majorUnit' || +value > 0)) chart.valueAxis[key] = +value;
      }
    }
  }
  for (const [i, item] of items.entries()) {
    const seriesType = attr(item, 'class').split(':').pop();
    if (seriesType && seriesType !== kind && !(pie && seriesType === 'circle')) return;
    const address = attr(item, 'values-cell-range-address');
    const match = /\.\$?([A-Z]+)\$?2:\.\$?\1\$?(\d+)$/.exec(address);
    if (!match || Number(match[2]) !== rows.length) return;
    const col = [...match[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
    if (col < 1 || col > items.length) return;
    const numbers: (number | null)[] = [];
    for (const row of values) {
      const value = row[col]?.trim();
      if (!value || value === 'NaN') numbers.push(null);
      else if (Number.isFinite(+value)) numbers.push(+value);
      else return;
    }
    const pointColors: (string | undefined)[] = [];
    for (const point of all(item, 'data-point')) {
      const repeat = Number(attr(point, 'repeated') || 1);
      if (!Number.isInteger(repeat) || repeat < 1 || pointColors.length + repeat > values.length) return;
      const color = fill(point);
      for (let j = 0; j < repeat; j++) pointColors.push(color);
    }
    const stroke = type === 'line' && getColor(prop(item, 'stroke-color', 'svg-compatible'));
    chart.series.push({ name: rows[0][col], values: numbers, color: stroke || fill(item) || base.palette[i % base.palette.length],
      pointColors, markers: prop(item, 'symbol-type') !== 'none', drawLine: type !== 'line' || prop(item, 'stroke', 'drawing') !== 'none' });
  }
  return chart;
}
