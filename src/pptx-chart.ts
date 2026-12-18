import { t } from './i18n';
import { chartLimits } from './chart-edit';
import { drawingColor, themeColor, type Theme } from './drawing';
import type { Chart, ChartSeries, Frame } from './model';
import { attr, child, children, isTrue, number, relationshipId, type PptxPackage } from './ooxml';

const chartTypes = { barChart: 'bar', lineChart: 'line', pieChart: 'pie', doughnutChart: 'doughnut' } as const;
const defaultPalette = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];
const maxPoints = 10000;

const val = (node: Element | undefined, name: string) => attr(child(node, name), 'val');
const enabled = (node: Element | undefined, name: string) => {
  const flag = child(node, name);
  return Boolean(flag && isTrue(attr(flag, 'val') ?? '1'));
};
const labelFlags = ['showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize'];

function visibleDataLabels(parent: Element) {
  const labels = child(parent, 'dLbls');
  if (!labels || enabled(labels, 'delete')) return false;
  return labelFlags.some((flag) => enabled(labels, flag)) || children(labels, 'dLbl').some((label) =>
    !enabled(label, 'delete') && (Boolean(child(label, 'tx')) || labelFlags.some((flag) => enabled(label, flag))));
}

function cache(source: Element | undefined) {
  for (const item of source?.children ?? []) {
    if (['numLit', 'strLit'].includes(item.localName)) return item;
    const data = child(item, 'numCache') ?? child(item, 'strCache') ?? child(item, 'multiLvlStrCache');
    if (data) return data;
  }
}

function points(source: Element | undefined) {
  const result: (string | undefined)[] = [];
  const data = cache(source);
  const container = child(data, 'lvl') ?? data;
  const count = number(child(data, 'ptCount'), 'val');
  if (Number.isInteger(count) && count > 0) result.length = Math.min(count, maxPoints);
  for (const point of children(container, 'pt')) {
    const index = number(point, 'idx', -1);
    if (Number.isInteger(index) && index >= 0 && index < maxPoints) result[index] = child(point, 'v')?.textContent ?? undefined;
  }
  return result;
}

function chartText(node: Element | undefined) {
  const rich = child(child(node, 'tx'), 'rich');
  if (rich) return children(rich, 'p').map((paragraph) =>
    Array.from(paragraph.getElementsByTagNameNS('*', 't')).map((run) => run.textContent ?? '').join('')).join(' ');
  const tx = child(node, 'tx');
  return child(tx, 'v')?.textContent ?? points(tx).find((value) => value !== undefined);
}

function solid(node: Element | undefined, theme: Theme) {
  return drawingColor(child(node, 'solidFill'), theme);
}

function chartSeries(series: Element, index: number, chart: Element, type: Chart['type'], palette: string[], theme: Theme): ChartSeries {
  const props = child(series, 'spPr');
  const line = child(props, 'ln');
  const lineColor = solid(line, theme);
  const marker = val(child(series, 'marker'), 'symbol');
  const pointColors: (string | undefined)[] = [];
  for (const point of children(series, 'dPt')) {
    const at = number(child(point, 'idx'), 'val', -1);
    if (Number.isInteger(at) && at >= 0 && at < maxPoints) pointColors[at] = solid(child(point, 'spPr'), theme);
  }
  return {
    name: chartText(series) || t("系列 {0}", index + 1),
    color: (type === 'line' ? lineColor : solid(props, theme)) ?? palette[index % palette.length],
    values: Array.from(points(child(series, 'val')), (value) => {
      const n = value?.trim() ? Number(value) : NaN;
      return Number.isFinite(n) ? n : null;
    }),
    pointColors,
    markers: marker ? marker !== 'none' : enabled(chart, 'marker'),
    drawLine: !child(line, 'noFill'),
  };
}

function axis(node: Element | undefined) {
  return {
    visible: Boolean(node) && !enabled(node, 'delete'),
    reversed: val(child(node, 'scaling'), 'orientation') === 'maxMin',
    labels: val(node, 'tickLblPos') !== 'none',
  };
}

function axisNumber(node: Element | undefined, key: string) {
  const result = number(child(node, key), 'val', NaN);
  return Number.isFinite(result) ? result : undefined;
}

export async function readChart(element: Element, frame: Frame, pack: PptxPackage, part: string, theme: Theme,
  onUnsupported: () => void): Promise<Chart | undefined> {
  const relationship = (await pack.relationships(part)).get(relationshipId(element) ?? '');
  const root = relationship?.type === 'chart' ? await pack.xml(relationship.target) : undefined;
  const external = child(root, 'externalData');
  const workbook = external && relationship && (await pack.relationships(relationship.target)).get(relationshipId(external) ?? '');
  return readChartRoot(root, frame, theme, onUnsupported, workbook);
}

export function readChartRoot(root: Element | undefined, frame: Frame, theme: Theme,
  onUnsupported: () => void, workbook?: { type: string; target: string }): Chart | undefined {
  const chart = child(root, 'chart');
  const plot = child(chart, 'plotArea');
  const plots = Array.from(plot?.children ?? []).filter((item) => item.localName.endsWith('Chart'));
  const plotType = plots.find((item) => Object.hasOwn(chartTypes, item.localName));
  if (!plotType) return;
  const type = chartTypes[plotType.localName as keyof typeof chartTypes];
  const palette = defaultPalette.map((color, index) => themeColor(theme, `accent${index + 1}`) ?? color);
  const seriesNodes = children(plotType, 'ser');
  const series = seriesNodes.map((item, index) => chartSeries(item, index, plotType, type, palette, theme));
  if (!series.some((item) => item.values.some((value) => value !== null))) return;
  const pie = type === 'pie' || type === 'doughnut';
  const labels = child(plotType, 'dLbls');
  const flags = labelFlags.filter(flag => enabled(labels, flag));
  const dataLabels = enabled(labels, 'delete') ? undefined : enabled(labels, 'showVal') ? 'value'
    : enabled(labels, 'showCatName') ? 'category' : pie && enabled(labels, 'showPercent') ? 'percent' : undefined;
  const complex = plots.length > 1 || (pie && series.length > 1) ||
    (visibleDataLabels(plotType) && (!dataLabels || flags.length > 1 || !!child(labels, 'dLbl'))) || seriesNodes.some(visibleDataLabels)
    || (type === 'line' && [plotType, ...seriesNodes].some((item) => enabled(item, 'smooth')));
  if (complex) onUnsupported();
  const categories: string[] = [];
  for (const [index, item] of seriesNodes.entries()) {
    const labels = points(child(item, 'cat'));
    for (let i = 0; i < Math.max(labels.length, series[index].values.length); i++) {
      categories[i] ??= labels[i] || '';
      if (!categories[i] && labels[i]) categories[i] = labels[i]!;
    }
  }
  const legendNode = child(chart, 'legend');
  const legend = val(legendNode, 'legendPos');
  const categoryAxis = child(plot, 'catAx') ?? child(plot, 'dateAx');
  const valueAxis = child(plot, 'valAx');
  const scaling = child(valueAxis, 'scaling');
  const grouping = val(plotType, 'grouping');
  const gaps = val(chart, 'dispBlanksAs');
  const background = child(root, 'spPr');
  const external = child(root, 'externalData');
  const unsupported = complex || child(root, 'pivotSource') || child(plot, 'dateAx') ||
    ['multiLvlStrRef', 'trendline', 'errBars', 'logBase', 'dTable', 'upDownBars'].some(name => plot?.getElementsByTagNameNS('*', name).length) ||
    seriesNodes.some(node => child(child(node, 'cat'), 'numRef') || child(child(node, 'cat'), 'numLit'));
  const editRestriction = external && (!workbook || workbook.type !== 'package' || !/\.xlsx$/i.test(workbook.target))
    ? t('此图表链接外部或特殊工作簿，仅支持对象操作。')
    : unsupported ? t('此图表包含复杂格式或数据源，仅支持对象操作。')
    : series.length > chartLimits.series || categories.length > chartLimits.categories ? t('图表数据超出编辑范围。') : undefined;
  return {
    sourceData: workbook && !editRestriction ? { workbook: workbook.target, series: seriesNodes } : undefined,
    kind: 'chart', frame, editRestriction, dataLabels, type, horizontal: val(plotType, 'barDir') === 'bar',
    series, categories: categories.map((label, index) => label || String(index + 1)), palette,
    varyColors: child(plotType, 'varyColors') ? enabled(plotType, 'varyColors') : pie,
    title: chartText(child(chart, 'title')),
    legend: legendNode ? legend === 'l' || legend === 't' || legend === 'b' || legend === 'tr' ? legend : 'r' : undefined,
    firstSliceAngle: number(child(plotType, 'firstSliceAng'), 'val') * Math.PI / 180,
    holeSize: Math.max(0.1, Math.min(0.9, number(child(plotType, 'holeSize'), 'val', 50) / 100)),
    grouping: grouping === 'stacked' || grouping === 'percentStacked' ? grouping : 'clustered',
    gaps: gaps === 'zero' || gaps === 'span' ? gaps : 'gap',
    background: child(background, 'noFill') ? undefined : solid(background, theme) ?? themeColor(theme, 'bg1') ?? '#fff',
    textColor: themeColor(theme, 'tx1') ?? '#333',
    categoryAxis: { ...axis(categoryAxis), between: val(valueAxis, 'crossBetween') === 'between' },
    valueAxis: { ...axis(valueAxis), grid: Boolean(child(valueAxis, 'majorGridlines')),
      min: axisNumber(scaling, 'min'), max: axisNumber(scaling, 'max'), majorUnit: axisNumber(valueAxis, 'majorUnit'),
      format: attr(child(valueAxis, 'numFmt'), 'formatCode') },
  };
}
