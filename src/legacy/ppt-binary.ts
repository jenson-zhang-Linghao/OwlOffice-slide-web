import { cssToHex } from '../font-colors';
import type { TextBody } from '../model';
import { binaryView } from './compound-file';
import { RecordType as R, type PptRecord } from './ppt-records';

export function concat(parts: Uint8Array[]) {
  const output = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
  let offset = 0;
  for (const part of parts) {
    output.set(part, offset);
    offset += part.length;
  }
  return output;
}

export function words(...values: number[]) {
  const bytes = new Uint8Array(values.length * 2);
  const view = binaryView(bytes);
  values.forEach((value, i) => view.setUint16(i * 2, Math.round(value), true));
  return bytes;
}

export function longs(...values: number[]) {
  const bytes = new Uint8Array(values.length * 4);
  const view = binaryView(bytes);
  values.forEach((value, i) => view.setUint32(i * 4, Math.round(value), true));
  return bytes;
}

export function raw(item: PptRecord) {
  return new Uint8Array(item.bytes.buffer, item.bytes.byteOffset - 8, item.bytes.length + 8);
}

export function atom(type: number, body: Uint8Array, version = 0, instance = 0) {
  if (instance > 4095) throw new RangeError('PPT record instance overflow');
  return concat([words(instance << 4 | version, type), longs(body.length), body]);
}

export function container(type: number, parts: Uint8Array[], instance = 0) {
  return atom(type, concat(parts), 15, instance);
}

export function replace(item: PptRecord, bytes: Uint8Array) {
  return atom(item.type, bytes, raw(item)[0] & 15, item.instance);
}

export function colorRef(color: string) {
  const hex = (cssToHex(color) ?? '#000000').replace('#', '');
  return parseInt(hex.slice(4) + hex.slice(2, 4) + hex.slice(0, 2), 16);
}

export function utf16le(value: string) {
  const bytes = new Uint8Array(value.length * 2);
  const view = binaryView(bytes);
  for (let i = 0; i < value.length; i++) view.setUint16(2 * i, value.charCodeAt(i), true);
  return bytes;
}

export class TextWriter {
  readonly added: Uint8Array[] = [];
  private readonly indices = new Map<string, number>();
  private next = 0;

  constructor(fonts: Map<number, string>) {
    for (const [id, name] of fonts) {
      this.indices.set(name, id);
      this.next = Math.max(this.next, id + 1);
    }
  }

  private font(name: string) {
    const known = this.indices.get(name);
    if (known !== undefined) return known;
    const bytes = new Uint8Array(68);
    bytes.set(utf16le(name.slice(0, 31)));
    const index = this.next++;
    this.added.push(atom(R.FontEntity, bytes, 0, index));
    this.indices.set(name, index);
    return index;
  }

  // StyleTextPropAtom counts UTF-16 code units, including the implicit final CR.
  encode(body: TextBody | string, kind: number) {
    const header = atom(R.TextHeader, longs(kind));
    if (typeof body === 'string') {
      return concat([header, atom(R.TextChars, utf16le(body.replace(/\r?\n/g, '\r')))]);
    }
    const paragraphs: Uint8Array[] = [], characters: Uint8Array[] = [];
    const numbered = body.paragraphs.some(p => p.list?.kind === 'number');
    const lines = body.paragraphs.map((p, paragraph) => {
      const group = numbered ? (paragraph & 15) << 10 : 0;
      const runs = p.runs.filter(r => r.text.length);
      if (!runs.length) runs.push({ text: '', style: p.style });
      const line = runs.map(({ text, style }, index) => {
        const flags = Number(style.bold) | Number(style.italic) << 1 | Number(style.underline) << 2;
        const length = text.length + Number(index === runs.length - 1);
        const font = this.font(style.font);
        const east = this.font(style.eastAsianFont || style.font);
        characters.push(longs(length, 0x2f0007 | group), words(flags | group, font, east, Math.max(1, style.size * .75)),
          longs(0xfe000000 | colorRef(style.color)), words((style.baseline ?? 0) * 100));
        return text.replace(/\n/g, '\x0b');
      }).join('');
      const alignment = p.align === 'center' ? 1 : p.align === 'right' || p.align === 'end' ? 2
        : p.align === 'justify' || p.align === 'distributed' ? 3 : 0;
      const spacing = p.lineSpacing;
      const marker = p.list?.kind === 'number' ? 0x2022 : p.bullet?.text.charCodeAt(0);
      paragraphs.push(longs(line.length + 1), words(p.level ?? 0), longs(0x7d01 | (marker ? 128 : 0)),
        words(marker ? 1 : 0), marker ? words(marker) : words(),
        words(alignment, spacing ? spacing.value * (spacing.relative ? 100 : -6) : 100,
          -p.before * 6, -p.after * 6, p.indent * 6, (p.indent + p.firstLineIndent) * 6));
      return line;
    });
    return concat([header, atom(R.TextChars, utf16le(lines.join('\r'))),
      atom(R.StyleText, concat([...paragraphs, ...characters]))]);
  }
}
