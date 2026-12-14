import type { Chart } from './model';

interface Box { x: number; y: number; width: number; height: number }
interface Datum { from: number; to: number }
interface LegendItem { name: string; color: string }

const axisColor = '#929292';
const gridColor = '#d5d5d5';

function drawLabel(ctx: CanvasRenderingContext2D, text: string, x: number, y: number, width: number) {
  if (!(width > 0)) return;
  if (ctx.measureText(text).width > width) {
    const characters = Array.from(text);
    let low = 0, high = characters.length;
    while (low < high) {
      const middle = Math.ceil((low + high) / 2);
      if (ctx.measureText(characters.slice(0, middle).join('') + '…').width <= width) low = middle;
      else high = middle - 1;
    }
    text = characters.slice(0, low).join('') + '…';
  }
  ctx.fillText(text, x, y, width);
}

function pointColor(chart: Chart, series: number, point: number) {
  return chart.series[series].pointColors[point] ??
    (chart.varyColors ? chart.palette[point % chart.palette.length] : chart.series[series].color);
}

function paintLegend(ctx: CanvasRenderingContext2D, chart: Chart, items: LegendItem[], box: Box, font: number) {
  if (!chart.legend || !items.length) return;
  const vertical = ['l', 'r', 'tr'].includes(chart.legend);
  const step = font * 1.65;
  const padding = font * 0.65;
  const swatch = font * 0.7;
  ctx.textAlign = 'left';
  ctx.font = `${font}px Arial, sans-serif`;
  const fit = (name: string) => Math.min(ctx.measureText(name).width, font * 12);
  const mark = (item: LegendItem, x: number, y: number, available: number) => {
    ctx.fillStyle = item.color;
    ctx.fillRect(x, y - swatch / 2, swatch, swatch);
    ctx.fillStyle = chart.textColor;
    drawLabel(ctx, item.name, x + swatch + padding / 2, y, available - swatch - padding / 2);
  };
  if (vertical) {
    const widest = items.reduce((width, item) => Math.max(width, fit(item.name)), 0);
    const width = Math.min(box.width * 0.37, widest + swatch + padding * 2);
    const count = Math.min(items.length, Math.max(0, Math.floor(box.height / step)));
    const x = chart.legend === 'l' ? box.x : box.x + box.width - width;
    const y = box.y + (chart.legend === 'tr' ? 0 : (box.height - step * count) / 2);
    for (let i = 0; i < count; i++) mark(items[i], x + padding / 2, y + step * (i + 0.5), width - padding);
    box.width -= width;
    if (chart.legend === 'l') box.x += width;
    return;
  }
  const rows: { item: LegendItem; width: number }[][] = [[]];
  const maxRows = Math.max(1, Math.floor(box.height * 0.26 / step));
  let used = 0;
  for (const item of items) {
    const width = Math.min(box.width, fit(item.name) + padding * 2 + swatch);
    if (used + width > box.width && rows.at(-1)!.length) {
      if (rows.length >= maxRows) break;
      rows.push([]);
      used = 0;
    }
    used += width;
    rows.at(-1)!.push({ item, width });
  }
  const height = rows.length * step;
  const top = chart.legend === 't' ? box.y : box.y + box.height - height;
  for (const [index, row] of rows.entries()) {
    let x = box.x + (box.width - row.reduce((total, cell) => total + cell.width, 0)) / 2;
    for (const { item, width } of row) {
      mark(item, x + padding / 2, top + step * (index + 0.5), width - padding);
      x += width;
    }
  }
  box.height -= height;
  if (chart.legend === 't') box.y += height;
}

function dataPainter(ctx: CanvasRenderingContext2D, chart: Chart, box: Box, font: number) {
  const occupied: Box[] = [];
  return (series: number, index: number, x: number, y: number, fraction?: number) => {
    const value = chart.series[series].values[index];
    if (!chart.dataLabels || value == null || occupied.length >= 250) return;
    const text = chart.dataLabels === 'category' ? chart.categories[index] :
      chart.dataLabels === 'percent' && fraction !== undefined ? Math.round(fraction * 1000) / 10 + '%' : String(value);
    if (!text) return;
    const width = Math.min(box.width, ctx.measureText(text).width + 8);
    const height = font * 1.35;
    const left = Math.max(box.x, Math.min(box.x + box.width - width, x - width / 2));
    const top = Math.max(box.y, Math.min(box.y + box.height - height, y - height / 2));
    if (occupied.some(b => left < b.x + b.width && left + width > b.x && top < b.y + b.height && top + height > b.y)) return;
    occupied.push({ x: left, y: top, width, height });
    ctx.save();
    ctx.fillStyle = '#ffffffde';
    ctx.fillRect(left, top, width, height);
    ctx.fillStyle = '#20344b';
    ctx.textAlign = 'center';
    drawLabel(ctx, text, left + width / 2, top + height / 2, width - 6);
    ctx.restore();
  };
}

function paintPie(ctx: CanvasRenderingContext2D, chart: Chart, box: Box, font: number) {
  const series = chart.series[0];
  const maximum = series.values.reduce<number>((max, value) => Math.max(max, Math.abs(value ?? 0)), 0);
  if (!(maximum > 0)) return;
  const total = series.values.reduce<number>((sum, value) => sum + Math.abs(value ?? 0) / maximum, 0);
  const x = box.x + box.width / 2;
  const y = box.y + box.height / 2;
  const radius = Math.min(box.width, box.height) * 0.46;
  if (!(radius > 0)) return;
  const hole = chart.type === 'doughnut' ? radius * chart.holeSize : 0;
  const paint = dataPainter(ctx, chart, box, font);
  const labels: (() => void)[] = [];
  let angle = chart.firstSliceAngle - Math.PI / 2;
  for (const [index, value] of series.values.entries()) {
    if (!value) continue;
    const end = angle + (Math.abs(value) / maximum / total) * 2 * Math.PI;
    ctx.beginPath();
    ctx.arc(x, y, radius, angle, end);
    if (hole) ctx.arc(x, y, hole, end, angle, true);
    else ctx.lineTo(x, y);
    ctx.closePath();
    ctx.fillStyle = pointColor(chart, 0, index);
    ctx.fill();
    if (chart.dataLabels) {
      const a = (angle + end) / 2;
      const d = radius * .65 + hole * .35;
      labels.push(() => paint(0, index, x + d * Math.cos(a), y + d * Math.sin(a), Math.abs(value) / maximum / total));
    }
    angle = end;
  }
  labels.forEach(draw => draw());
}

function plotData(chart: Chart) {
  const stacked = chart.grouping !== 'clustered';
  return chart.categories.map((_, index) => {
    const entries = chart.series.map((series) => series.values[index] ?? null);
    const max = chart.grouping === 'percentStacked'
      ? entries.reduce<number>((largest, value) => Math.max(largest, Math.abs(value ?? 0)), 0) : 0;
    const total = max ? entries.reduce<number>((sum, value) => sum + Math.abs(value ?? 0) / max, 0) : 1;
    let positive = 0, negative = 0;
    return entries.map((value): Datum | null => {
      if (value === null && chart.gaps !== 'zero') return null;
      const amount = max ? (value ?? 0) / max / total : value ?? 0;
      if (!stacked) return { from: 0, to: amount };
      if (amount >= 0) {
        const from = positive;
        positive += amount;
        return { from, to: positive };
      }
      const from = negative;
      negative += amount;
      return { from, to: negative };
    });
  });
}

function valueScale(chart: Chart, data: (Datum | null)[][]) {
  let low = Infinity, high = -Infinity;
  for (const row of data) {
    for (const item of row) {
      if (!item) continue;
      low = Math.min(low, item.to, chart.type === 'bar' ? item.from : item.to);
      high = Math.max(high, item.to, chart.type === 'bar' ? item.from : item.to);
    }
  }
  if (!Number.isFinite(low) || !Number.isFinite(high)) return;
  if (low === high) {
    if (!low) high = 1;
    else if (low > 0) low = 0;
    else high = 0;
  }
  const { min, max, majorUnit } = chart.valueAxis;
  const range = (max ?? high) - (min ?? low);
  if (!(range > 0) || !Number.isFinite(range)) return;
  const rough = range / 5;
  const magnitude = 10 ** Math.floor(Math.log10(rough));
  const normalized = rough / magnitude;
  const nice = ([1, 2, 2.5, 5, 10].find((step) => step >= normalized) ?? 10) * magnitude;
  const unit = majorUnit && majorUnit > 0 && range / majorUnit <= 100 ? majorUnit : nice;
  if (!(unit > 0)) return;
  const lower = min ?? Math.floor(low / unit) * unit;
  const upper = max ?? Math.ceil(high / unit) * unit;
  if (!(upper > lower)) return;
  const ticks: number[] = [];
  const first = Math.ceil(lower / unit - 1e-10) * unit;
  for (let i = 0; i <= 100 && first + i * unit <= upper + unit * 1e-9; i++) {
    const tick = first + i * unit;
    ticks.push(Math.abs(tick) < unit * 1e-9 ? 0 : tick);
  }
  const coordinate = (value: number) => {
    const fraction = Math.max(-1, Math.min(2, (value - lower) / (upper - lower)));
    return chart.valueAxis.reversed ? 1 - fraction : fraction;
  };
  return { ticks, coordinate };
}

function formatTick(chart: Chart, value: number) {
  const format = chart.valueAxis.format ?? '';
  const percent = chart.grouping === 'percentStacked' || format.includes('%');
  const decimals = /\.([0#]+)/.exec(format)?.[1].length;
  const scaled = percent ? value * 100 : value;
  const formatted = Math.abs(scaled) >= 1e9 || (scaled && Math.abs(scaled) < 1e-5)
    ? scaled.toExponential(2)
    : decimals !== undefined || percent
      ? scaled.toLocaleString(undefined, { minimumFractionDigits: Math.min(6, decimals ?? 0),
        maximumFractionDigits: Math.min(6, decimals ?? 0), useGrouping: format.includes(',') })
      : String(Number(scaled.toPrecision(7)));
  return formatted + (percent ? '%' : '');
}

function paintCartesian(ctx: CanvasRenderingContext2D, chart: Chart, area: Box, font: number) {
  const { categories, horizontal, categoryAxis, valueAxis } = chart;
  if (!categories.length) return;
  const data = plotData(chart);
  const scale = valueScale(chart, data);
  if (!scale) return;
  const ticks = scale.ticks.map((value) => ({ value, label: formatTick(chart, value) }));
  const labels = horizontal ? categories : ticks.map(({ label }) => label);
  const sideAxis = horizontal ? categoryAxis : valueAxis;
  const bottomAxis = horizontal ? valueAxis : categoryAxis;
  const margin = sideAxis.visible && sideAxis.labels
    ? Math.min(area.width * 0.32, labels.reduce((width, label) => Math.max(width, ctx.measureText(label).width), 0) + font)
    : font * 0.5;
  const box = { x: area.x + margin, y: area.y + font * 0.6, width: area.width - margin - font,
    height: area.height - font * (bottomAxis.visible && bottomAxis.labels ? 2.1 : 1.1) };
  if (box.width < 2 || box.height < 2) return;
  const farX = box.x + box.width;
  const farY = box.y + box.height;
  const categorySize = horizontal ? box.height : box.width;
  const centered = chart.type === 'bar' || categoryAxis.between || categories.length === 1;
  const step = categorySize / (centered ? categories.length : categories.length - 1);
  const category = (index: number) => {
    const order = categoryAxis.reversed ? categories.length - 1 - index : index;
    return horizontal ? farY - (order + 0.5) * step : box.x + (order + (centered ? 0.5 : 0)) * step;
  };
  const value = (number: number) => horizontal
    ? box.x + scale.coordinate(number) * box.width : farY - scale.coordinate(number) * box.height;
  const line = (x1: number, y1: number, x2: number, y2: number) => {
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
  };
  ctx.lineWidth = 0.75;
  ctx.fillStyle = chart.textColor;
  ctx.strokeStyle = gridColor;
  ctx.textAlign = horizontal ? 'center' : 'right';
  for (const tick of ticks) {
    const pos = value(tick.value);
    if (valueAxis.grid) {
      if (horizontal) line(pos, box.y, pos, farY);
      else line(box.x, pos, farX, pos);
    }
    if (valueAxis.visible && valueAxis.labels) {
      if (horizontal) drawLabel(ctx, tick.label, pos, farY + font, box.width / Math.max(ticks.length - 1, 1));
      else drawLabel(ctx, tick.label, box.x - font * 0.48, pos, margin - font * 0.5);
    }
  }
  if (categoryAxis.visible && categoryAxis.labels) {
    ctx.textAlign = horizontal ? 'right' : 'center';
    const interval = Math.max(1, Math.ceil((horizontal ? font * 1.4 : font * 3) / step));
    for (let i = 0; i < categories.length; i += interval) {
      if (horizontal) drawLabel(ctx, categories[i], box.x - font * 0.48, category(i), margin - font * 0.5);
      else drawLabel(ctx, categories[i], category(i), farY + font, Math.min(step * interval * 0.95, box.width));
    }
  }
  ctx.strokeStyle = axisColor;
  if (sideAxis.visible) line(box.x, box.y, box.x, farY);
  if (bottomAxis.visible) line(box.x, farY, farX, farY);
  if (chart.type === 'bar' && valueAxis.visible) {
    const baseline = value(0);
    if (horizontal && baseline > box.x && baseline < farX) line(baseline, box.y, baseline, farY);
    if (!horizontal && baseline < farY && baseline > box.y) line(box.x, baseline, farX, baseline);
  }
  ctx.save();
  ctx.beginPath();
  ctx.rect(box.x, box.y, box.width, box.height);
  ctx.clip();
  if (chart.type === 'bar') {
    const count = chart.grouping === 'clustered' ? chart.series.length : 1;
    const thickness = step * 0.73 / count;
    for (const [index, entries] of data.entries()) {
      const start = category(index) - thickness * count / 2;
      for (const [series, entry] of entries.entries()) {
        if (!entry) continue;
        const position = start + (count > 1 ? series * thickness : 0);
        const from = value(entry.from);
        const to = value(entry.to);
        ctx.fillStyle = pointColor(chart, series, index);
        if (horizontal) ctx.fillRect(Math.min(from, to), position, Math.abs(to - from), thickness * 0.96);
        else ctx.fillRect(position, Math.min(from, to), thickness * 0.96, Math.abs(to - from));
      }
    }
  } else {
    for (const [index, series] of chart.series.entries()) {
      ctx.strokeStyle = series.color;
      ctx.lineWidth = Math.max(1, font * 0.17);
      ctx.lineJoin = 'round';
      if (series.drawLine) {
        let connected = false;
        ctx.beginPath();
        for (let i = 0; i < data.length; i++) {
          const point = data[i][index];
          if (point) {
            if (connected) ctx.lineTo(category(i), value(point.to));
            else ctx.moveTo(category(i), value(point.to));
            connected = true;
          } else if (chart.gaps !== 'span') connected = false;
        }
        ctx.stroke();
      }
      if (series.markers) {
        for (let i = 0; i < data.length; i++) {
          const point = data[i][index];
          if (!point) continue;
          ctx.fillStyle = pointColor(chart, index, i);
          ctx.beginPath();
          ctx.arc(category(i), value(point.to), font * 0.27, 0, 2 * Math.PI);
          ctx.fill();
        }
      }
    }
  }
  ctx.restore();
  if (chart.dataLabels) {
    const paint = dataPainter(ctx, chart, box, font);
    const count = chart.type === 'bar' && chart.grouping === 'clustered' ? chart.series.length : 1;
    for (const [index, entries] of data.entries()) {
      for (const [series, entry] of entries.entries()) {
        if (!entry) continue;
        const pos = category(index) + (count > 1 ? ((series + .5) / count - .5) * step * .73 : 0);
        const end = value(entry.to), start = value(entry.from);
        const v = chart.type === 'line' ? end - font : chart.grouping === 'clustered'
          ? end + Math.sign(end - start) * font : (start + end) / 2;
        paint(series, index, horizontal ? v : pos, horizontal ? pos : v);
      }
    }
  }
}

export function paintChart(ctx: CanvasRenderingContext2D, chart: Chart) {
  const { width, height } = chart.frame;
  if (width <= 0 || height <= 0) return;
  ctx.save();
  ctx.beginPath();
  ctx.rect(0, 0, width, height);
  ctx.clip();
  if (chart.background) {
    ctx.fillStyle = chart.background;
    ctx.fillRect(0, 0, width, height);
  }
  const font = Math.max(7, Math.min(14, Math.min(width, height) / 16));
  const inset = font * 0.65;
  const box = { x: inset, y: inset, width: width - 2 * inset, height: height - 2 * inset };
  ctx.textBaseline = 'middle';
  if (chart.title) {
    const size = font * 1.4;
    ctx.font = `600 ${size}px Arial, sans-serif`;
    ctx.textAlign = 'center';
    ctx.fillStyle = chart.textColor;
    drawLabel(ctx, chart.title, width / 2, box.y + size * 0.6, box.width);
    box.y += size * 1.5;
    box.height -= size * 1.5;
  }
  const pie = chart.type === 'pie' || chart.type === 'doughnut';
  if (chart.legend && box.width > 0 && box.height > 0) {
    const legend = pie ? chart.categories.slice(0, chart.series[0].values.length).map((name, index) =>
      ({ name, color: pointColor(chart, 0, index) })) : chart.series;
    paintLegend(ctx, chart, legend, box, font);
  }
  if (box.width > 0 && box.height > 0) {
    ctx.font = `${font}px Arial, sans-serif`;
    if (pie) paintPie(ctx, chart, box, font);
    else paintCartesian(ctx, chart, box, font);
  }
  ctx.restore();
}
