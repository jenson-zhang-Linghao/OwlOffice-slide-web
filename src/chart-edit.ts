import { t } from './i18n';
import type { Chart, Presentation, SlideObject } from './model';

export type ChartObject = Chart & SlideObject;
export const palettes = [
  ['#3268BB', '#F28A43', '#28A18E', '#EDBA43', '#8257BE', '#D95769'],
  ['#154874', '#247ABE', '#4CA5DC', '#80C8E8', '#408D9D', '#246597'],
  ['#166B65', '#61B488', '#F5B859', '#DE7561', '#616FA5', '#8CC2BB'],
  ['#65399B', '#D76885', '#EC9B46', '#548ECC', '#55ABAE', '#A386BE'],
];
export const chartLimits = { categories: 500, series: 32 };
export const circular = (chart: Chart) => chart.type === 'pie' || chart.type === 'doughnut';

export function createChart(deck: Pick<Presentation, 'width' | 'height'>): ChartObject {
  const width = deck.width * .62, height = deck.height * .68;
  const palette = palettes[0];
  return {
    kind: 'chart', name: t('图表'), title: t('季度销售额'), type: 'bar', horizontal: false, grouping: 'clustered',
    frame: { x: (deck.width - width) / 2, y: (deck.height - height) / 2, width, height, rotation: 0, flipX: false, flipY: false },
    legend: 'b', categories: [t('第一季度'), t('第二季度'), t('第三季度'), t('第四季度')],
    series: [{ name: t('销售额'), values: [42, 65, 53, 86], color: palette[0], markers: true, drawLine: true, pointColors: [] }],
    palette, varyColors: false, firstSliceAngle: 0, holeSize: .55, background: '#FFFFFF', textColor: '#24364B', gaps: 'gap',
    categoryAxis: { visible: true, reversed: false, labels: true, between: true },
    valueAxis: { visible: true, reversed: false, labels: true, grid: true },
  };
}

export function changeChartType(chart: ChartObject, type: Chart['type'], horizontal = false): ChartObject {
  if (chart.type === type && chart.horizontal === horizontal) return chart;
  const pie = type === 'pie' || type === 'doughnut';
  if (pie && chart.series.length !== 1) throw new Error(t('饼图和圆环图仅支持一个系列，请先保留一个系列。'));
  const restore = circular(chart) && !pie;
  return { ...chart, type, dataLabels: !pie && chart.dataLabels === 'percent' ? 'value' : chart.dataLabels,
    horizontal: type === 'bar' && horizontal, varyColors: pie,
    grouping: pie ? 'clustered' : chart.grouping,
    series: chart.series.map(s => ({ ...s, pointColors: pie && circular(chart) ? s.pointColors : [],
      markers: type === 'line', drawLine: true })),
    categoryAxis: { ...chart.categoryAxis, visible: restore || chart.categoryAxis.visible, between: type === 'bar' },
    valueAxis: { ...chart.valueAxis, visible: restore || chart.valueAxis.visible, grid: restore || chart.valueAxis.grid } };
}

export function recolorChart(chart: ChartObject, palette: string[]): ChartObject {
  return { ...chart, palette, varyColors: circular(chart),
    series: chart.series.map((s, i) => ({ ...s, pointColors: [], color: palette[i % palette.length] })) };
}

// The first row holds series names, the first column holds categories.
export function chartRows(chart: Chart): string[][] {
  return [['', ...chart.series.map(s => s.name)], ...chart.categories.map((name, i) =>
    [name, ...chart.series.map(s => String(s.values[i] ?? ''))])];
}

export function withChartRows(chart: ChartObject, rows: string[][], removed?: { row?: number; col?: number }): ChartObject {
  const count = rows.length - 1, width = rows[0].length - 1;
  if (width !== chart.series.length || count !== chart.categories.length) {
    if (chart.graphSource) throw new Error(t('Microsoft Graph 图表只能修改现有单元格。'));
    if (chart.excelSource) throw new Error(t('粘贴范围超出 Excel 图表的原始数据区域。'));
  }
  if (chart.excelSource) {
    const previous = chartRows(chart);
    if (chart.excelSource.locked.some((line, r) => line.some((locked, c) => locked && previous[r][c] !== rows[r][c])))
      throw new Error(t('选区包含只读单元格，未修改数据。'));
  }
  function header(value: string, original?: string) {
    if ((chart.graphSource || chart.excelSource) && value === original) return original;
    const name = value?.trim();
    if (chart.excelSource && (name.length > 32767 || /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(name)))
      throw new Error(t('Excel 图表名称包含无效字符或过长。'));
    if (chart.graphSource && name?.length > 255)
      throw new Error(t('Microsoft Graph 的类别和系列名称最多为 255 个字符。'));
    return name;
  }
  if (width < 1 || count < 1 || width > chartLimits.series || count > chartLimits.categories)
    throw new Error(t('请保留 1 至 500 个类别、1 至 32 个系列。'));
  if (circular(chart) && width !== 1) throw new Error(t('饼图和圆环图仅支持一个系列。'));
  const categories = rows.slice(1).map((row, i) => header(row[0], chart.categories[i]) || t('类别 ') + (i + 1));
  const series = rows[0].slice(1).map((label, i) => {
    const old = chart.series[removed?.col && i >= removed.col - 1 ? i + 1 : i];
    const values = rows.slice(1).map((row, r) => {
      const str = row[i + 1]?.trim();
      if (!str) return null;
      const value = Number(str);
      if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(str) || !Number.isFinite(value))
        throw new Error(t("第 {0} 个类别、系列 {1} 需要数字或空白。", r + 1, i + 1));
      return value;
    });
    const pointColors = old?.pointColors.slice() ?? [];
    if (removed?.row) pointColors.splice(removed.row - 1, 1);
    return { name: header(label, old?.name) || t('系列 ') + (i + 1), values, pointColors: pointColors.slice(0, count),
      color: old?.color ?? chart.palette[i % chart.palette.length], markers: old?.markers ?? true, drawLine: old?.drawLine ?? true };
  });
  if (!series.some(s => s.values.some(v => v !== null))) throw new Error(t('请至少保留一个数值。'));
  return { ...chart, categories, series, sourceData: undefined };
}

export function pasteChartData(chart: ChartObject, row: number, col: number, text: string) {
  if (text.length > 1000000) throw new Error(t('请分批粘贴图表数据。'));
  const pasted = text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map(line => line.split('\t'));
  const rows = chartRows(chart);
  let width = rows[0].length;
  for (const line of pasted) width = Math.max(width, col + line.length);
  if (row + pasted.length > chartLimits.categories + 1 || width > chartLimits.series + 1)
    throw new Error(t('粘贴范围超过 500 个类别或 32 个系列。'));
  while (rows.length < row + pasted.length) rows.push([]);
  for (const line of rows) while (line.length < width) line.push('');
  pasted.forEach((line, r) => line.forEach((value, c) => { rows[row + r][col + c] = value; }));
  return withChartRows(chart, rows);
}

export function transposeChart(chart: ChartObject) {
  const rows = chartRows(chart);
  return withChartRows(chart, rows[0].map((_, i) => rows.map(row => row[i])));
}
