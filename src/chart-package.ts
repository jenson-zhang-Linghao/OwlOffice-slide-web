import JSZip from 'jszip';
import { chartRows, circular } from './chart-edit';
import { cssToHex } from './font-colors';
import type { Chart } from './model';

const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const base = 'http://schemas.openxmlformats.org/';
const office = base + 'officeDocument/2006/relationships';
const sheet = base + 'spreadsheetml/2006/main';
const content = 'application/vnd.openxmlformats-officedocument.';
const escape = (s: string) => s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
  .replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');

function column(index: number): string {
  return (index >= 26 ? column(Math.floor(index / 26) - 1) : '') + String.fromCharCode(65 + index % 26);
}

export function chartWorkbook(chart: Chart) {
  const zip = new JSZip();
  const relationship = (kind: string, target: string) => header + `<Relationships xmlns="${base}package/2006/relationships">
    <Relationship Id="rId1" Type="${office}/${kind}" Target="${target}"/></Relationships>`;
  zip.file('[Content_Types].xml', header + `<Types xmlns="${base}package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="${content}spreadsheetml.sheet.main+xml"/>
    <Override PartName="/xl/worksheets/sheet1.xml" ContentType="${content}spreadsheetml.worksheet+xml"/></Types>`);
  zip.file('_rels/.rels', relationship('officeDocument', 'xl/workbook.xml'));
  zip.file('xl/workbook.xml', header + `<workbook xmlns="${sheet}" xmlns:r="${office}">
    <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', relationship('worksheet', 'worksheets/sheet1.xml'));
  const data = chartRows(chart).map((row, r) => {
    const cells = row.map((value, c) => {
      if (!value) return '';
      const address = column(c) + (r + 1);
      // Names are literal strings, including values beginning with "=".
      return r && c ? `<c r="${address}"><v>${value}</v></c>` :
        `<c r="${address}" t="inlineStr"><is><t xml:space="preserve">${escape(value)}</t></is></c>`;
    });
    return `<row r="${r + 1}">${cells.join('')}</row>`;
  });
  zip.file('xl/worksheets/sheet1.xml', header + `<worksheet xmlns="${sheet}"><sheetData>${data.join('')}</sheetData></worksheet>`);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const fill = (color?: string) => color ?
  `<a:solidFill><a:srgbClr val="${(cssToHex(color) ?? '#4472C4').slice(1)}"/></a:solidFill>` : '<a:noFill/>';
const val = (name: string, value: string | number | boolean) =>
  `<c:${name} val="${typeof value === 'boolean' ? Number(value) : escape(String(value))}"/>`;

function reference(kind: 'str' | 'num', col: number, items: (string | number | null)[], title = false) {
  const key = '$' + column(col) + '$';
  const range = title ? key + '1' : key + '2:' + key + (items.length + 1);
  const values = items.map((item, i) => item == null ? '' :
    `<c:pt idx="${i}"><c:v>${escape(String(item))}</c:v></c:pt>`).join('');
  return `<c:${kind}Ref><c:f>Sheet1!${range}</c:f><c:${kind}Cache>${kind === 'num' ? '<c:formatCode>General</c:formatCode>' : ''}
    ${val('ptCount', items.length)}${values}</c:${kind}Cache></c:${kind}Ref>`;
}

function axes(chart: Chart) {
  const { categoryAxis: cat, valueAxis: axis, horizontal } = chart;
  const common = (id: number, props: typeof cat | typeof axis, position: string) =>
    val('axId', id) + '<c:scaling>' + val('orientation', props.reversed ? 'maxMin' : 'minMax') +
    ('max' in props && props.max !== undefined ? val('max', props.max) : '') +
    ('min' in props && props.min !== undefined ? val('min', props.min) : '') + '</c:scaling>' +
    val('delete', !props.visible) + val('axPos', position);
  const ticks = (labels: boolean, cross: number) => val('majorTickMark', 'none') + val('minorTickMark', 'none') +
    val('tickLblPos', labels ? 'nextTo' : 'none') + val('crossAx', cross) + val('crosses', 'autoZero');
  const format = chart.grouping === 'percentStacked' ? '0%' : axis.format || 'General';
  return `<c:catAx>${common(1, cat, horizontal ? 'l' : 'b')}${ticks(cat.labels, 2)}</c:catAx>
    <c:valAx>${common(2, axis, horizontal ? 'b' : 'l')}${axis.grid ? '<c:majorGridlines/>' : ''}
    <c:numFmt formatCode="${escape(format)}" sourceLinked="0"/>${ticks(axis.labels, 1)}
    ${val('crossBetween', cat.between ? 'between' : 'midCat')}${axis.majorUnit ? val('majorUnit', axis.majorUnit) : ''}</c:valAx>`;
}

export function chartXml(chart: Chart, ns: { a: string; r: string }) {
  const pie = circular(chart), line = chart.type === 'line';
  const title = chart.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escape(chart.title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : '';
  const series = chart.series.map((s, i) => {
    const color = fill(s.color);
    const stroke = line ? `<a:ln w="25400">${s.drawLine ? color : fill()}</a:ln>` : color;
    const marker = line ? `<c:marker>${val('symbol', s.markers ? 'circle' : 'none')}<c:spPr>${color}</c:spPr></c:marker>` : '';
    const points = chart.categories.map((_, j) => {
      const c = s.pointColors[j] ?? (chart.varyColors ? chart.palette[j % chart.palette.length] : undefined);
      return c ? `<c:dPt>${val('idx', j)}<c:spPr>${fill(c)}</c:spPr></c:dPt>` : '';
    }).join('');
    return `<c:ser>${val('idx', i)}${val('order', i)}<c:tx>${reference('str', i + 1, [s.name], true)}</c:tx>
      <c:spPr>${stroke}</c:spPr>${marker}${points}<c:cat>${reference('str', 0, chart.categories)}</c:cat>
      <c:val>${reference('num', i + 1, chart.categories.map((_, j) => s.values[j] ?? null))}</c:val></c:ser>`;
  }).join('');
  const direction = chart.type === 'bar' ? val('barDir', chart.horizontal ? 'bar' : 'col') : '';
  const grouping = pie ? '' : val('grouping', line && chart.grouping === 'clustered' ? 'standard' : chart.grouping);
  const labels = chart.dataLabels ? '<c:dLbls>' + val('showLegendKey', false) + val('showVal', chart.dataLabels === 'value') +
    val('showCatName', chart.dataLabels === 'category') + val('showSerName', false) +
    val('showPercent', chart.dataLabels === 'percent') + val('showBubbleSize', false) + '</c:dLbls>' : '';
  const options = pie ? val('firstSliceAng', Math.round(chart.firstSliceAngle * 180 / Math.PI)) +
    (chart.type === 'doughnut' ? val('holeSize', Math.round(chart.holeSize * 100)) : '')
    : (line ? val('smooth', false) : val('overlap', chart.grouping === 'clustered' ? 0 : 100)) + val('axId', 1) + val('axId', 2);
  const tag = 'c:' + chart.type + 'Chart';
  const legend = chart.legend ? `<c:legend>${val('legendPos', chart.legend)}</c:legend>` : '';
  return header + `<c:chartSpace xmlns:c="${ns.a.replace(/main$/, 'chart')}" xmlns:a="${ns.a}" xmlns:r="${ns.r}">
    <c:chart>${title}${val('autoTitleDeleted', !title)}<c:plotArea><c:layout/>
    <${tag}>${direction}${grouping}${val('varyColors', chart.varyColors)}${series}${labels}${options}</${tag}>
    ${pie ? '' : axes(chart)}</c:plotArea>${legend}${val('plotVisOnly', true)}${val('dispBlanksAs', chart.gaps)}</c:chart>
    <c:spPr>${fill(chart.background)}<a:ln><a:noFill/></a:ln></c:spPr>
    <c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
}
