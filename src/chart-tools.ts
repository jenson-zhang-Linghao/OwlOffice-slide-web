import { onLanguageChange, t } from './i18n';
import { changeChartType, chartLimits, chartRows, circular, palettes, pasteChartData, recolorChart, transposeChart, withChartRows, type ChartObject } from './chart-edit';
import type { Chart, SlideObject } from './model';

const get = (id: string) => document.getElementById(id)!;
const field = (id: string) => get(id) as HTMLInputElement;
const button = (id: string) => get(id) as HTMLButtonElement;

export class ChartTools {
  private tab = button('tab-chart');
  private ribbon = get('panel-chart');
  private pane = get('chart-pane');
  private table = this.pane.querySelector('table')!;
  private chart?: ChartObject;
  private seen = new WeakSet<ChartObject>();

  constructor(private commit: (original: ChartObject, next: ChartObject) => void, private prepare: () => void) {
    button('chart-data').onclick = () => this.pane.hidden ? this.open() : this.close();
    button('close-chart').onclick = () => this.close();
    button('chart-transpose').onclick = () => this.change(transposeChart);
    for (const b of this.ribbon.querySelectorAll<HTMLButtonElement>('[data-chart-type]')) {
      const type = b.dataset.chartType as Chart['type'] | 'horizontal';
      b.onclick = () => this.change(chart => changeChartType(chart, type === 'horizontal' ? 'bar' : type, type === 'horizontal'));
    }
    field('chart-title').onchange = e => this.change(chart => ({ ...chart, title: (e.target as HTMLInputElement).value.trim() || undefined }));
    field('chart-title').onkeydown = e => {
      if (e.isComposing) return;
      if (e.key === 'Escape') field('chart-title').value = this.chart?.title ?? '';
      if (e.key === 'Escape' || e.key === 'Enter') field('chart-title').blur();
    };
    get('chart-legend').onchange = () => this.change(chart => ({ ...chart, legend: field('chart-legend').value as Chart['legend'] || undefined }));
    get('chart-labels').onchange = () => this.change(chart => ({ ...chart, dataLabels: field('chart-labels').value as Chart['dataLabels'] || undefined }));
    get('chart-group').onchange = () => this.change(chart => ({ ...chart, grouping: field('chart-group').value as Chart['grouping'],
      valueAxis: { ...chart.valueAxis, min: undefined, max: undefined, majorUnit: undefined, format: undefined } }));
    field('chart-gridlines').onchange = () => this.change(chart => ({ ...chart,
      valueAxis: { ...chart.valueAxis, grid: field('chart-gridlines').checked } }));
    palettes.forEach((palette, i) => {
      const b = document.createElement('button');
      onLanguageChange(() => { b.title = [t('经典'), t('海蓝'), t('青绿'), t('暮色')][i]; });
      b.type = 'button';
      onLanguageChange(() => { b.setAttribute('aria-label', t('配色 · ') + b.title); });
      for (const color of palette) {
        const chip = document.createElement('i');
        chip.style.background = color;
        b.append(chip);
      }
      b.onclick = () => this.change(chart => recolorChart(chart, palette));
      get('chart-palettes').append(b);
    });
    button('chart-add-row').onclick = () => {
      if (!this.chart) return;
      const row = this.chart.categories.length + 1;
      this.change(c => pasteChartData(c, row, 0, t('类别 ') + row + '\t0'));
      this.focus(row, 0);
    };
    button('chart-add-series').onclick = () => {
      if (!this.chart) return;
      const col = this.chart.series.length + 1;
      this.change(c => pasteChartData(c, 0, col, t('系列 ') + col + '\n0'));
      this.focus(0, col);
    };
    this.pane.onkeydown = e => {
      if (e.isComposing) return;
      if (e.key === 'Escape') {
        if (e.target instanceof HTMLInputElement) e.target.value = e.target.defaultValue;
        this.close();
      }
      e.stopPropagation();
    };
    this.table.onchange = e => {
      const input = e.target as HTMLInputElement;
      const row = Number(input.dataset.row), col = Number(input.dataset.col);
      this.change(c => pasteChartData(c, row, col, input.value));
      input.value = input.defaultValue;
    };
    this.table.onpaste = e => {
      const input = e.target;
      const text = e.clipboardData?.getData('text/plain');
      if (!(input instanceof HTMLInputElement) || !text || !/[\t\n\r]/.test(text)) return;
      e.preventDefault();
      this.change(c => pasteChartData(c, Number(input.dataset.row), Number(input.dataset.col), text));
    };
    this.table.onkeydown = e => {
      const input = e.target;
      if (e.isComposing || !(input instanceof HTMLInputElement) || e.key !== 'Enter') return;
      e.preventDefault();
      input.blur();
      this.focus(Number(input.dataset.row) + (e.shiftKey ? -1 : 1), Number(input.dataset.col));
    };
  }

  retainsSelection(object?: SlideObject) {
    return object?.kind === 'chart' && this.seen.has(object) && (!this.pane.hidden || !this.ribbon.hidden);
  }

  sync(object?: SlideObject, legacy = false) {
    const chart = object?.kind === 'chart' ? object : undefined;
    const old = this.chart;
    this.chart = chart;
    this.tab.hidden = !chart;
    if (!chart) {
      this.pane.hidden = true;
      if (!this.ribbon.hidden) get('tab-home').click();
      return;
    }
    this.seen.add(chart);
    if (!old) this.tab.click();
    if (chart === old) return;
    if (chart.editRestriction) this.pane.hidden = true;
    const graph = !!chart.graphSource;
    const excel = !!chart.excelSource;
    const limited = graph || excel || !!chart.editRestriction;
    get('chart-message').textContent = chart.editRestriction ?? (graph ? t('Microsoft Graph 图表只能修改现有单元格。')
      : excel ? t('Excel 图表仅支持编辑原区域中的非公式单元格。') : '');
    get('chart-error').textContent = '';
    get('chart-import-hint').hidden = legacy || !chart.origin;
    get('chart-ppt-hint').hidden = !legacy || graph || excel;
    get('chart-excel-hint').hidden = !excel;
    get('chart-graph-hint').hidden = !graph;
    for (const control of this.ribbon.querySelectorAll<HTMLInputElement>('button, input, select')) control.disabled = limited;
    button('chart-data').disabled = !!chart.editRestriction;
    for (const b of this.ribbon.querySelectorAll<HTMLButtonElement>('[data-chart-type]')) {
      b.setAttribute('aria-pressed', String(b.dataset.chartType === (chart.horizontal ? 'horizontal' : chart.type)));
    }
    field('chart-title').value = chart.title ?? '';
    field('chart-legend').value = chart.legend ?? '';
    field('chart-group').value = chart.grouping;
    field('chart-labels').value = chart.dataLabels ?? '';
    get('chart-percent').hidden = !circular(chart);
    field('chart-percent').disabled = !circular(chart);
    field('chart-gridlines').checked = chart.valueAxis.grid && !circular(chart);
    field('chart-group').disabled = field('chart-gridlines').disabled = limited || circular(chart);
    button('chart-add-series').disabled = limited || circular(chart) || chart.series.length >= chartLimits.series;
    button('chart-add-row').disabled = limited || chart.categories.length >= chartLimits.categories;
    button('chart-data').setAttribute('aria-expanded', String(!this.pane.hidden));
    if (!this.pane.hidden && (old?.series !== chart.series || old?.categories !== chart.categories)) this.render(chart);
  }

  open() {
    if (!this.chart) return;
    this.tab.click();
    if (this.chart.editRestriction) return;
    this.prepare();
    this.pane.hidden = false;
    button('chart-data').setAttribute('aria-expanded', 'true');
    this.render(this.chart);
  }

  close() {
    if (this.pane.hidden) return;
    this.pane.hidden = true;
    button('chart-data').setAttribute('aria-expanded', 'false');
    get('slide').focus({ preventScroll: true });
  }

  private change(apply: (chart: ChartObject) => ChartObject) {
    const chart = this.chart;
    if (!chart || chart.editRestriction) return;
    try {
      const next = apply(chart);
      if (next !== chart) this.commit(chart, { ...next, edited: true });
    } catch (e) {
      get(this.pane.hidden ? 'chart-message' : 'chart-error').textContent = (e as Error).message;
    }
  }

  private focus(row: number, col: number) {
    this.table.rows[row]?.cells[col]?.querySelector('input')?.select();
  }

  private render(chart: ChartObject) {
    const rows = chartRows(chart);
    // Keep input nodes stable during blur so a click on the next cell still reaches it.
    const rebuild = this.table.rows.length !== rows.length || this.table.rows[0]?.cells.length !== rows[0].length;
    if (rebuild) this.table.replaceChildren();
    rows.forEach((values, r) => {
      const row = this.table.rows[r] ?? this.table.insertRow();
      values.forEach((value, c) => {
        const cell = row.cells[c] ?? row.insertCell();
        if (!r && !c) { cell.textContent = t('类别'); return; }
        let input = cell.querySelector('input');
        if (!input) {
          input = document.createElement('input');
          input.dataset.row = String(r);
          input.dataset.col = String(c);
          input.setAttribute('aria-label', !r ? t('系列名称 ') + c : !c ? t('类别 ') + r : t("类别 {0} 系列 {1}", r, c));
          if (r && c) input.inputMode = 'decimal';
          cell.append(input);
          if (!r || !c) {
            const remove = document.createElement('button');
            remove.type = 'button';
            remove.textContent = '×';
            remove.title = c ? t('删除系列 ') + c : t('删除类别 ') + r;
            remove.onclick = () => this.change(current => {
              const data = chartRows(current);
              if (r) data.splice(r, 1);
              else data.forEach(line => line.splice(c, 1));
              return withChartRows(current, data, { row: r, col: c });
            });
            cell.append(remove);
          }
        }
        const remove = cell.querySelector('button');
        if (remove) remove.disabled = !!chart.graphSource || !!chart.excelSource || (c ? chart.series.length === 1 : chart.categories.length === 1);
        input.readOnly = !!chart.excelSource?.locked[r]?.[c];
        input.title = input.readOnly ? t('此单元格为公式或不支持直接编辑。') : '';
        input.defaultValue = input.value = value;
        if (!r) cell.style.boxShadow = 'inset 0 3px ' + chart.series[c - 1].color;
      });
    });
  }
}
