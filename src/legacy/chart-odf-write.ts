import JSZip from 'jszip';
import { circular } from '../chart-edit';
import { cssToHex } from '../font-colors';
import type { Chart } from '../model';
import { chartMime } from './chart-odf';

const odf = 'urn:oasis:names:tc:opendocument:xmlns:';
const xml = '<?xml version="1.0" encoding="UTF-8"?>';
const escape = (s: string) => s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
  .replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
const color = (value: string) => cssToHex(value) ?? '#3268BB';

function column(i: number): string {
  return (i >= 26 ? column(Math.floor(i / 26) - 1) : '') + String.fromCharCode(65 + i % 26);
}

function dataTable(chart: Chart) {
  const string = (value: string) => `<table:table-cell office:value-type="string"><text:p>${escape(value)}</text:p></table:table-cell>`;
  const rows = chart.categories.map((name, i) => {
    const values = chart.series.map(s => {
      const n = s.values[i] ?? 'NaN';
      return `<table:table-cell office:value-type="float" office:value="${n}"><text:p>${n}</text:p></table:table-cell>`;
    });
    return `<table:table-row>${string(name)}${values.join('')}</table:table-row>`;
  });
  return `<table:table table:name="local-table">
    <table:table-header-columns><table:table-column/></table:table-header-columns>
    <table:table-columns><table:table-column table:number-columns-repeated="${chart.series.length}"/></table:table-columns>
    <table:table-header-rows><table:table-row><table:table-cell/>${chart.series.map(s => string(s.name)).join('')}</table:table-row></table:table-header-rows>
    <table:table-rows>${rows.join('')}</table:table-rows></table:table>`;
}

function chartContent(chart: Chart) {
  const type = chart.type === 'pie' ? 'circle' : chart.type === 'doughnut' ? 'ring' : chart.type;
  const pie = circular(chart);
  const styles: string[] = [];
  function style(name: string, props = '', paint = '', text = '') {
    styles.push(`<style:style style:family="chart" style:name="${name}">
      <style:chart-properties ${props}/><style:graphic-properties ${paint}/>
      <style:text-properties fo:color="${color(chart.textColor)}" ${text}/></style:style>`);
    return name;
  }
  const fill = (value?: string) => value ? `draw:fill="solid" draw:fill-color="${color(value)}"` : 'draw:fill="none"';
  style('chart', '', 'draw:stroke="none" ' + fill(chart.background));
  style('title', 'chart:auto-position="true"', '', 'fo:font-size="16pt" fo:font-weight="bold"');
  style('legend', 'chart:auto-position="true"', 'draw:stroke="none" draw:fill="none"');
  const gap = chart.gaps === 'zero' ? 'use-zero' : chart.gaps === 'span' ? 'ignore' : 'leave-gap';
  style('plot', `chart:auto-position="true" chart:auto-size="true" chart:vertical="${chart.horizontal}"
    chart:stacked="${chart.grouping !== 'clustered'}" chart:percentage="${chart.grouping === 'percentStacked'}"
    chart:treat-empty-cells="${gap}" chart:angle-offset="${chart.firstSliceAngle}"
    chart:hole-size="${Math.round(chart.holeSize * 100)}%"`);
  const axis = (dim: 'x' | 'y', props: string, content: string) => {
    const a = dim === 'x' ? chart.categoryAxis : chart.valueAxis;
    style(dim, `chart:display-label="${a.labels}" chart:reverse-direction="${a.reversed}" ${props}`,
      `draw:stroke="${a.visible ? 'solid' : 'none'}" svg:stroke-color="#929292"`);
    return `<chart:axis chart:dimension="${dim}" chart:name="primary-${dim}" chart:style-name="${dim}">${content}</chart:axis>`;
  };
  const count = chart.categories.length;
  const range = (c: string) => `local-table.$${c}$2:.$${c}$${count + 1}`;
  const x = axis('x', '', `<chart:categories table:cell-range-address="${range('A')}"/>`);
  const scale = [['minimum', chart.valueAxis.min], ['maximum', chart.valueAxis.max], ['interval-major', chart.valueAxis.majorUnit]]
    .map(([key, value]) => value === undefined ? '' : `chart:${key}="${value}"`).join(' ');
  const y = pie ? '' : axis('y', scale, chart.valueAxis.grid ? '<chart:grid chart:class="major"/>' : '');
  const labels = chart.dataLabels === 'category' ? 'chart:data-label-text="true"' :
    chart.dataLabels ? `chart:data-label-number="${chart.dataLabels === 'percent' ? 'percentage' : 'value'}"` : '';
  const series = chart.series.map((s, i) => {
    const c = column(i + 1);
    const line = type === 'line' && s.drawLine;
    const marker = type === 'line' && s.markers ? 'automatic' : 'none';
    const name = style('s' + i, `chart:symbol-type="${marker}" ${labels}`,
      `${fill(s.color)} draw:stroke="${line ? 'solid' : 'none'}" svg:stroke-color="${color(s.color)}" svg:stroke-width="0.07cm"`);
    const points = chart.categories.map((_, j) => {
      const custom = s.pointColors[j] ?? (chart.varyColors ? chart.palette[j % chart.palette.length] : undefined);
      if (!custom) return '<chart:data-point/>';
      const point = style(`p${i}_${j}`, labels, fill(custom) + ' draw:stroke="none"');
      return `<chart:data-point chart:style-name="${point}"/>`;
    });
    return `<chart:series chart:style-name="${name}" chart:class="chart:${pie ? 'circle' : type}"
      chart:values-cell-range-address="${range(c)}" chart:label-cell-address="local-table.$${c}$1">${points.join('')}</chart:series>`;
  });
  const legend = chart.legend && ({ t: 'top', b: 'bottom', l: 'start', r: 'end', tr: 'top-end' })[chart.legend];
  const cm = (px: number) => (px * 2.54 / 96).toFixed(3) + 'cm';
  return xml + `<office:document-content office:version="1.3"
    ${['office','chart','text','table','style','draw'].map(ns => `xmlns:${ns}="${odf}${ns === 'draw' ? 'drawing' : ns}:1.0"`).join(' ')}
    xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:fo="${odf}xsl-fo-compatible:1.0" xmlns:svg="${odf}svg-compatible:1.0">
    <office:automatic-styles>${styles.join('')}</office:automatic-styles>
    <office:body><office:chart><chart:chart chart:class="chart:${type}" chart:style-name="chart"
      svg:width="${cm(chart.frame.width)}" svg:height="${cm(chart.frame.height)}" xlink:href="." xlink:type="simple">
    ${chart.title ? `<chart:title chart:style-name="title"><text:p>${escape(chart.title)}</text:p></chart:title>` : ''}
    ${legend ? `<chart:legend chart:style-name="legend" chart:legend-position="${legend}"/>` : ''}
    <chart:plot-area chart:style-name="plot">${x}${y}${series.join('')}</chart:plot-area>${dataTable(chart)}
    </chart:chart></office:chart></office:body></office:document-content>`;
}

export function chartPackage(chart: Chart) {
  const zip = new JSZip();
  zip.file('mimetype', chartMime, { compression: 'STORE' });
  zip.file('content.xml', chartContent(chart));
  zip.file('styles.xml', xml + `<office:document-styles xmlns:office="${odf}office:1.0" office:version="1.3"><office:styles/></office:document-styles>`);
  zip.file('META-INF/manifest.xml', xml + `<manifest:manifest xmlns:manifest="${odf}manifest:1.0" manifest:version="1.3">
    <manifest:file-entry manifest:full-path="/" manifest:media-type="${chartMime}"/>
    <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
    <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>`);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
