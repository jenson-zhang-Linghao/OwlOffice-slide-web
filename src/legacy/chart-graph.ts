import { chartLimits, createChart } from '../chart-edit';
import type { Chart, Frame } from '../model';
import { binaryView } from './compound-file';
import { concat, words } from './ppt-binary';

// MS-OGRAPH 2.1.7.3 and 2.3. Graph and Excel both call their stream
// "Workbook". Only Graph uses 0680 and a chart sheet of type 8000.
const B = {
  blank: 1, number: 3, eof: 10, label: 516, bof: 2057, chart: 4098, series: 4099,
  seriesText: 4109, legend: 4117, bar: 4119, line: 4120, pie: 4121, text: 4133,
  objectLink: 4135, begin: 4147, end: 4148, reference: 4177, datasheet: 4178,
  rows: 4179, columns: 4180, orient: 4181, linked: 4190,
};
// Area, scatter, 3D, radar, surface, trendlines, error bars and split pies.
const unsupported = new Set([4122, 4123, 4154, 4158, 4159, 4160, 4171, 4187, 4193]);
interface RecordData { type: number; offset: number; data: Uint8Array }
const word = (r: RecordData, offset = 0) => binaryView(r.data).getUint16(offset, true);

function sheet(bytes: Uint8Array) {
  const view = binaryView(bytes);
  const records: RecordData[] = [];
  let part = 0, start = true, count = 0;
  for (let pos = 0; pos < bytes.length && ++count <= 60000;) {
    const type = view.getUint16(pos, true), length = view.getUint16(pos + 2, true);
    const end = pos + 4 + length;
    if (length > 8224 || end > bytes.length || start !== (type === B.bof)) return;
    const r = { type, offset: pos, data: bytes.subarray(pos + 4, end) };
    if (start && (word(r) !== 0x680 || word(r, 2) !== (part ? 0x8000 : 5))) return;
    if (part) records.push(r);
    start = type === B.eof;
    if (start && ++part === 2) return records;
    pos = end;
  }
}

function label(r: RecordData) {
  const p = r.type === B.label ? 7 : 2;
  const n = r.data[p], wide = r.data[p + 1];
  if (wide > 1 || p + 2 + n * (wide + 1) !== r.data.length) return;
  let result = '';
  for (let i = p + 2; i < r.data.length; i += wide + 1)
    result += String.fromCharCode(wide ? word(r, i) : r.data[i]);
  return result;
}

// ExcludeRows and ExcludeColumns contain pairs of inclusive start and
// exclusive end indices. Skipped cells must survive a data edit unchanged.
function included(record: RecordData, limit: number) {
  const indices: number[] = [];
  let previous = 0;
  for (let p = 0; p < record.data.length; p += 4) {
    const from = word(record, p), to = word(record, p + 2);
    if (from < previous || to <= from || to > 4000 || to - from + indices.length > limit + 1) return;
    for (let i = Math.max(1, from); i < to; i++) indices.push(i);
    previous = to;
  }
  return indices.length && indices.length <= limit ? indices : undefined;
}

function parse(bytes: Uint8Array, frame: Frame) {
  const records = sheet(bytes);
  if (!records || records.some(r => unsupported.has(r.type) || r.type === B.linked)) return;
  const one = (id: number) => {
    const found = records.filter(r => r.type === id);
    return found.length === 1 ? found[0] : undefined;
  };
  const orient = one(B.orient), rows = one(B.rows), cols = one(B.columns);
  const data = one(B.datasheet), plot = one(B.chart);
  const types = records.filter(r => r.type === B.bar || r.type === B.line || r.type === B.pie);
  if (!orient || orient.data.length !== 6 || orient.data[0] > 1 || !rows || !cols ||
    !data || !plot || plot.offset <= data.offset || types.length !== 1) return;
  const byRow = !!orient.data[0];
  const series = included(byRow ? rows : cols, chartLimits.series);
  const categories = included(byRow ? cols : rows, chartLimits.categories);
  if (!series || !categories) return;
  const kind = types[0], pie = kind.type === B.pie, bar = kind.type === B.bar;
  if (pie && series.length !== 1) return;
  const hole = pie ? word(kind, 2) : 0;
  const flags = pie ? 0 : word(kind, bar ? 4 : 0);
  const stack = bar ? flags >> 1 : flags;
  const base = createChart(frame);
  const chart: Chart = { ...base, frame, title: undefined, categories: [], series: [],
    type: pie ? hole ? 'doughnut' : 'pie' : bar ? 'bar' : 'line',
    horizontal: bar && !!(flags & 1), varyColors: pie,
    grouping: stack & 2 ? 'percentStacked' : stack & 1 ? 'stacked' : 'clustered',
    firstSliceAngle: pie ? word(kind) : 0, holeSize: hole ? hole / 100 : base.holeSize,
    legend: one(B.legend) ? 'r' : undefined };
  const cells = new Map<number, RecordData>();
  const cell = (s: number, c: number) => cells.get(s * 4000 + c);
  const caches = new Map<number, RecordData>();
  let depth = 0, seriesDepth = 0, index = -1, text: string | undefined;
  let refs = 0, nameRef = false;
  for (const r of records) {
    if (r.offset > data.offset && r.offset < plot.offset &&
      (r.type === B.number || r.type === B.label || r.type === B.blank)) {
      const row = word(r), col = word(r, 2);
      const key = byRow ? row * 4000 + col : col * 4000 + row;
      if (row >= 4000 || col >= 4000 || cells.has(key)) return;
      cells.set(key, r);
    }
    if (r.type === B.series) {
      if (seriesDepth || ++index >= series.length || word(r, 4) !== categories.length || word(r, 6) !== categories.length) return;
      seriesDepth = depth + 1;
      refs = 0;
    }
    if (r.type === B.begin) depth++;
    if (r.type === B.end) {
      if (depth === seriesDepth) {
        if (refs !== 7) return;
        seriesDepth = 0;
      }
      if (--depth < 0) return;
    }
    // BRAI 0, 1 and 2 must point at the name, values and category
    // headers of this series. Never rewrite a custom legend entry.
    if (seriesDepth && depth === seriesDepth && r.type === B.reference && r.data[0] <= 2) {
      const id = r.data[0];
      if (r.data.length !== 8 || ![1, 2].includes(r.data[1]) || (refs & (1 << id)) ||
        word(r, 6) !== (id === 2 ? 0 : series[index])) return;
      refs |= 1 << id;
    }
    if (r.type === B.text) text = undefined;
    if (r.type === B.seriesText) {
      if (nameRef) caches.set(index, r);
      else if (!seriesDepth) text = label(r);
    }
    nameRef = !!seriesDepth && depth === seriesDepth && r.type === B.reference && r.data[0] === 0;
    if (r.type === B.objectLink && word(r) === 1) chart.title = text;
  }
  if (depth || seriesDepth || index + 1 !== series.length) return;
  for (const c of categories) {
    const header = cell(0, c);
    const name = header?.type === B.label && label(header);
    if (!name) return;
    chart.categories.push(name);
  }
  for (const [i, s] of series.entries()) {
    const header = cell(s, 0), cache = caches.get(i);
    const name = header?.type === B.label && label(header);
    if (!name || (cache && label(cache) !== name)) return;
    const values: (number | null)[] = [];
    for (const c of categories) {
      const r = cell(s, c);
      if (r?.type === B.blank && r.data.length === 7) values.push(null);
      else if (r?.type === B.number && r.data.length === 15) {
        const v = binaryView(r.data).getFloat64(7, true);
        if (!Number.isFinite(v)) return;
        values.push(v);
      } else return;
    }
    chart.series.push({ name, values, color: base.palette[i % base.palette.length],
      pointColors: [], markers: kind.type === B.line, drawLine: true });
  }
  return { chart, series, categories, caches, cell };
}

export function readGraph(bytes: Uint8Array, frame: Frame) {
  try { return parse(bytes, frame)?.chart; }
  catch (error) {
    if (!(error instanceof RangeError)) throw error;
  }
}

// Patch individual BIFF records. Preserve number formats, hidden data,
// drawing records, and any other data following the chart sheet.
export function updateGraph(bytes: Uint8Array, next: Chart) {
  const source = parse(bytes, next.frame);
  if (!source || source.series.length !== next.series.length || source.categories.length !== next.categories.length ||
    next.type !== source.chart.type || next.horizontal !== source.chart.horizontal) return;
  const { cell, caches, series, categories, chart } = source;
  const changes = new Map<RecordData, Uint8Array>();
  function text(r: RecordData, value: string) {
    const prefix = r.data.subarray(0, r.type === B.label ? 7 : 2);
    const unicode = new Uint8Array(value.length * 2);
    const view = binaryView(unicode);
    for (let i = 0; i < value.length; i++) view.setUint16(i * 2, value.charCodeAt(i), true);
    const body = concat([prefix, Uint8Array.of(value.length, 1), unicode]);
    changes.set(r, concat([words(r.type, body.length), body]));
  }
  for (const [i, c] of categories.entries()) {
    const value = next.categories[i];
    if (!value || value.length > 255) return;
    if (value !== chart.categories[i]) text(cell(0, c)!, value);
  }
  for (const [i, s] of series.entries()) {
    const { name, values } = next.series[i];
    if (!name || name.length > 255 || values.length !== categories.length) return;
    if (name !== chart.series[i].name) {
      text(cell(s, 0)!, name);
      const cache = caches.get(i);
      if (cache) text(cache, name);
    }
    for (const [j, c] of categories.entries()) {
      const value = values[j];
      if (value === chart.series[i].values[j]) continue;
      const r = cell(s, c)!;
      const body = new Uint8Array(value === null ? 7 : 15);
      body.set(r.data.subarray(0, 7));
      if (value !== null) {
        if (!Number.isFinite(value)) return;
        binaryView(body).setFloat64(7, value, true);
      }
      changes.set(r, concat([words(value === null ? B.blank : B.number, body.length), body]));
    }
  }
  if (!changes.size) return bytes;
  const parts: Uint8Array[] = [];
  let pos = 0;
  for (const [r, replacement] of [...changes].sort(([a], [b]) => a.offset - b.offset)) {
    parts.push(bytes.subarray(pos, r.offset), replacement);
    pos = r.offset + 4 + r.data.length;
  }
  return concat([...parts, bytes.subarray(pos)]);
}
