import type { TextBody, TextStyle } from '../model';
import type { ListMarker } from '../lists';
import { cssToHex } from '../font-colors';
import { binaryView } from './compound-file';
import { atom, concat, container, longs, raw, utf16le, words } from './ppt-binary';
import { field, recordAt, records, RecordType as R, utf16, type PptRecord } from './ppt-records';

const ppt9 = '___PPT9';
const extra = 'OWLOFFICE_TEXT_1';
const layout = 'OWLOFFICE_LAYOUT_1';
const schemes = ['alphaLcPeriod', 'alphaUcPeriod', 'arabicParenR', 'arabicPeriod',
  '', '', '', '', 'alphaLcParenBoth', 'alphaLcParenR', 'alphaUcParenBoth', 'alphaUcParenR',
  'arabicParenBoth', 'arabicPlain'];

export function tagName(tag: PptRecord) {
  if (tag.type !== R.BinaryTag) return;
  const name = records(tag)[0];
  return name?.type === R.CString ? utf16.decode(name.bytes) : undefined;
}

export function tagData(parent: PptRecord | undefined, name: string) {
  const group = records(parent).find(r => r.type === R.ProgTags);
  const tag = records(group).find(r => tagName(r) === name);
  return records(tag).find(r => r.type === R.TagData);
}

export function patchTags(parent: PptRecord | undefined, type: number, changes: Map<string, Uint8Array | undefined>) {
  const items = records(parent);
  const group = items.find(r => r.type === R.ProgTags);
  const tags = records(group).filter(r => !changes.has(tagName(r) ?? '')).map(raw);
  for (const [name, data] of changes) {
    if (data) tags.push(container(R.BinaryTag, [atom(R.CString, utf16le(name)), atom(R.TagData, data)]));
  }
  const parts = items.filter(r => r !== group).map(raw);
  if (tags.length) parts.splice(group ? items.indexOf(group) : parts.length, 0, container(R.ProgTags, tags));
  return parts.length ? container(type, parts) : undefined;
}

// MS-PPT StyleTextProp9 stores one entry per consecutive group of character
// runs. The four-bit group index in the main style stream wraps every 16.
export function numberStyles(body?: TextBody) {
  if (!body?.paragraphs.some(p => p.list?.kind === 'number')) return;
  const parts = body.paragraphs.map(p => {
    const list = p.list;
    if (list?.kind !== 'number') return concat([longs(0x02000000), words(0), longs(0, 0)]);
    const id = schemes.indexOf(list.type);
    return concat([longs(0x03000000), words(1, id < 0 ? 3 : id,
      Math.min(32767, Math.max(1, list.start ?? 1))), longs(0, 0)]);
  });
  return atom(R.Style9, concat(parts));
}

export function readNumberStyles(data?: Uint8Array) {
  const result: (Extract<ListMarker, { kind: 'number' }> | undefined)[] = [];
  if (!data) return result;
  const view = binaryView(data);
  let pos = 0;
  function short() { const v = view.getUint16(pos, true); pos += 2; return v; }
  function long() { const v = view.getUint32(pos, true); pos += 4; return v; }
  try {
    while (pos < data.length) {
      const pf = long();
      if (pf & 0x800000) short();
      const enabled = pf & 0x2000000 ? short() : 0;
      const type = pf & 0x1000000 ? schemes[short()] : 'arabicPeriod';
      const start = pf & 0x1000000 ? short() : 1;
      if (long() & 0x100000) long(); // TextCFException9.pp10runid
      const si = long();
      if (si & ~0x60) return [];
      if (si & 0x40) short();
      if (si & 0x20) long();
      result.push(enabled && type ? { kind: 'number', type, start } : undefined);
    }
  } catch (error) {
    if (error instanceof RangeError) return [];
    throw error;
  }
  return result;
}

// Legacy character records have no strike, highlight or tracking fields.
// Keep the additional properties in an optional application tag, bound to
// the exact native text and style runs. Never store a duplicate of the text.
function fingerprint(text: string, styles: Uint8Array) {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 16777619);
  for (const byte of styles) hash = Math.imul(hash ^ byte, 16777619);
  return hash >>> 0;
}

function extraStyles(body: TextBody | undefined, encoded: Uint8Array) {
  if (!body) return;
  const entries: Uint8Array[] = [];
  let index = 0;
  for (const p of body.paragraphs) {
    const runs = p.runs.filter(r => r.text.length);
    for (const [i, { style }] of (runs.length ? runs : [p]).entries()) {
      const restart = !i && p.list?.kind === 'number' && p.list.restart;
      const highlight = cssToHex(style.highlight ?? undefined);
      if (style.strike || highlight || style.spacing || restart) {
        const bytes = longs(index, Number(style.strike) | (restart ? 2 : 0),
          highlight ? parseInt(highlight.slice(1), 16) : 0xffffffff, 0, 0);
        binaryView(bytes).setFloat64(12, style.spacing ?? 0, true);
        entries.push(bytes);
      }
      index++;
    }
  }
  if (!entries.length) return;
  const text = recordAt(encoded, recordAt(encoded, 0).end);
  const styles = recordAt(encoded, text.end);
  return concat([longs(fingerprint(utf16.decode(text.bytes), styles.bytes)), ...entries]);
}

export function readExtras(data: Uint8Array | undefined, text: string, styles: Uint8Array,
  runs: { rules: Partial<TextStyle>; restart?: boolean }[]) {
  if (!data || data.length < 4 || (data.length - 4) % 20 || data.length > 4 + 20 * runs.length) return;
  const view = binaryView(data);
  if (view.getUint32(0, true) !== fingerprint(text, styles)) return;
  for (let at = 4; at < data.length; at += 20) {
    const run = runs[view.getUint32(at, true)];
    if (!run) continue;
    const flags = view.getUint32(at + 4, true), color = view.getUint32(at + 8, true);
    const spacing = view.getFloat64(at + 12, true);
    if (flags & 1) run.rules.strike = true;
    if (flags & 2) run.restart = true;
    if (color <= 0xffffff) run.rules.highlight = '#' + color.toString(16).padStart(6, '0').toUpperCase();
    if (spacing && Number.isFinite(spacing) && Math.abs(spacing) < 10000) run.rules.spacing = spacing;
  }
}

// Native character sizes are whole points. Keep precise sizes, capitals and kerning
// with the column settings, tied to the same native text and style bytes as the other extras.
function writeLayout(body: TextBody | undefined, encoded: Uint8Array) {
  if (!body) return;
  const entries: Uint8Array[] = [];
  let index = 0;
  for (const p of body.paragraphs) {
    const runs = p.runs.filter(r => r.text.length);
    for (const { style } of runs.length ? runs : [p]) {
      const caps = style.caps === 'all' ? 1 : style.caps === 'small' ? 2 : 0;
      const fractional = Math.abs(style.size - Math.round(style.size * .75) * 4 / 3) > 1e-8;
      if (fractional || caps || style.kerning !== undefined) {
        const entry = longs(index, caps, 0, 0, 0, 0);
        const view = binaryView(entry);
        view.setFloat64(8, fractional ? style.size : 0, true);
        view.setFloat64(16, style.kerning ?? -1, true);
        entries.push(entry);
      }
      index++;
    }
  }
  if (!entries.length && !body.columns && !body.columnGap && !body.rtlColumns) return;
  const text = recordAt(encoded, recordAt(encoded, 0).end);
  const styles = recordAt(encoded, text.end);
  const header = longs(fingerprint(utf16.decode(text.bytes), styles.bytes), body.columns ?? 0, 0, 0, Number(!!body.rtlColumns));
  binaryView(header).setFloat64(8, body.columnGap ?? 0, true);
  return concat([header, ...entries]);
}

export function readLayout(data: Uint8Array | undefined, text: string, styles?: Uint8Array) {
  if (!styles || !data || data.length < 20 || (data.length - 20) % 24 ||
    data.length > 20 + 24 * (text.length + 1)) return;
  const view = binaryView(data);
  if (view.getUint32(0, true) !== fingerprint(text, styles)) return;
  const count = view.getUint32(4, true), gap = view.getFloat64(8, true);
  if (count > 16 || !Number.isFinite(gap) || gap < 0 || gap > 10000) return;
  const runs = new Map<number, Partial<TextStyle>>();
  for (let at = 20; at < data.length; at += 24) {
    const caps = view.getUint32(at + 4, true), size = view.getFloat64(at + 8, true), kern = view.getFloat64(at + 16, true);
    const style: Partial<TextStyle> = {};
    if (caps === 1 || caps === 2) style.caps = caps === 1 ? 'all' : 'small';
    if (size > 0 && size <= 6000) style.size = size;
    if (kern >= 0 && kern <= 10000) style.kerning = kern;
    runs.set(view.getUint32(at, true), style);
  }
  return { runs, body: { columns: count || undefined, columnGap: gap || undefined,
    rtlColumns: view.getUint32(16, true) === 1 || undefined } };
}

export function shapeTextTags(parent?: PptRecord) {
  return { style9: records(tagData(parent, ppt9)).find(r => r.type === R.Style9)?.bytes,
    extra: tagData(parent, extra)?.bytes, layoutData: tagData(parent, layout)?.bytes };
}

export function writeTextTags(parent: PptRecord | undefined, body: TextBody | undefined, encoded: Uint8Array,
  style9: Uint8Array | undefined) {
  return patchTags(parent, R.ClientData, new Map([[ppt9, style9], [extra, extraStyles(body, encoded)],
    [layout, writeLayout(body, encoded)]]));
}

// A placeholder can reference text in SlideListWithText. PowerPoint indexes
// these styles by the slide ID (not the persist ID) and the outline index.
export class OutlineStyles {
  private readonly info?: PptRecord;
  private readonly data: PptRecord[];
  private readonly styles = new Map<number, Map<number, PptRecord>>();
  private readonly updated: Uint8Array[] = [];
  private changed = false;

  constructor(atoms: PptRecord[]) {
    this.info = atoms.find(r => r.type === R.DocInfo);
    this.data = records(tagData(this.info, ppt9));
    const entries = records(this.data.find(r => r.type === R.OutlineStyles9));
    for (let i = 0; i + 1 < entries.length; i++) {
      const header = entries[i], style = entries[i + 1];
      const id = field(header, 0);
      if (id === undefined || header.type !== R.OutlineHeader9 || style.type !== R.Style9) continue;
      if (!this.styles.has(id)) this.styles.set(id, new Map());
      this.styles.get(id)!.set(header.instance, style);
    }
  }

  get(id: number, index: number) { return this.styles.get(id)?.get(index)?.bytes; }

  append(id: number, oldId: number, texts: Uint8Array[], changes: Map<number, Uint8Array | undefined>) {
    for (const [index, text] of texts.entries()) {
      const old = this.styles.get(oldId)?.get(index);
      const style = changes.has(index) ? changes.get(index) : old && raw(old);
      if ((changes.has(index) && (old || style)) || (id !== oldId && style)) this.changed = true;
      if (!style) continue;
      this.updated.push(atom(R.OutlineHeader9, longs(id, field(recordAt(text, 0), 0) ?? 4), 0, index), style);
    }
  }

  finish() {
    if (!this.changed) return;
    const keep = this.data.filter(r => r.type !== R.OutlineStyles9).map(raw);
    if (this.updated.length) keep.push(container(R.OutlineStyles9, this.updated));
    return patchTags(this.info, R.DocInfo, new Map([[ppt9, keep.length ? concat(keep) : undefined]]))
      ?? container(R.DocInfo, []);
  }
}
