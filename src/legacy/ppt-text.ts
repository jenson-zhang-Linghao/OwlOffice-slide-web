import { numberParagraphs } from '../lists';
import { readExtras, type readLayout, readNumberStyles } from './ppt-text-tags';
import { t } from '../i18n';
import type { Paragraph, TextRun, TextStyle } from '../model';
import { binaryView } from './compound-file';
import { field, masterToPx, RecordType, utf16, type PptRecord } from './ppt-records';

export interface LegacyText {
  kind: number;
  value: string;
  style?: Uint8Array;
  style9?: Uint8Array;
  extra?: Uint8Array;
  layout?: ReturnType<typeof readLayout>;
}

interface ParagraphRules {
  align?: Paragraph['align'];
  bullet?: boolean;
  bulletChar?: string;
  bulletFont?: string;
  bulletColor?: string;
  leftMargin?: number;
  indent?: number;
  line?: number;
  before?: number;
  after?: number;
}

interface TextRules {
  paragraph: ParagraphRules;
  character: Partial<TextStyle>;
}

type TextLevel = [kind: number, level: number];
export type MasterTextStyles = Map<string, TextRules>;
export interface TextContext {
  fonts: Map<number, string>;
  colors: string[];
  styles: MasterTextStyles;
  onUnsupported: () => void;
}

const key = ([kind, level]: TextLevel) => `${kind}:${level}`;

export function legacyText(atoms: PptRecord[]): LegacyText {
  const header = atoms.find((item) => item.type === RecordType.TextHeader);
  const chars = atoms.find((item) => item.type === RecordType.TextChars || item.type === RecordType.TextBytes);
  let value = '';
  if (chars?.type === RecordType.TextChars) value = utf16.decode(chars.bytes);
  if (chars?.type === RecordType.TextBytes) {
    const chunks: string[] = [];
    for (let start = 0; start < chars.bytes.length; start += 8192) {
      chunks.push(String.fromCharCode(...chars.bytes.subarray(start, start + 8192)));
    }
    value = chunks.join('');
  }
  return { kind: field(header, 0) ?? 4, value: value.replace(/\x00+$/, ''),
    style: atoms.find((item) => item.type === RecordType.StyleText)?.bytes };
}

class Cursor {
  private readonly view: DataView;
  offset = 0;

  constructor(bytes: Uint8Array) { this.view = binaryView(bytes); }
  get remaining() { return this.view.byteLength - this.offset; }
  u16() { const value = this.view.getUint16(this.offset, true); this.offset += 2; return value; }
  i16() { return this.u16() << 16 >> 16; }
  u32() { const value = this.view.getUint32(this.offset, true); this.offset += 4; return value; }
  skip(count: number) {
    if (count > this.remaining) throw new RangeError(t('PPT 文本格式记录不完整。'));
    this.offset += count;
  }
}

function charColor(value: number, colors: string[]) {
  const index = value >>> 24;
  if (index === 0xfe) return `rgb(${value & 255},${value >>> 8 & 255},${value >>> 16 & 255})`;
  return colors[index];
}

function paragraphRules(cursor: Cursor, ctx: TextContext): ParagraphRules {
  const mask = cursor.u32();
  const rules: ParagraphRules = {};
  const flags = mask & 0xf ? cursor.u16() : 0;
  if (mask & 1) rules.bullet = Boolean(flags & 1);
  if (mask & (1 << 7)) rules.bulletChar = String.fromCharCode(cursor.u16());
  if (mask & (1 << 4)) {
    const font = ctx.fonts.get(cursor.u16());
    if (flags & 2 && font) rules.bulletFont = font;
  }
  if (mask & (1 << 6)) cursor.skip(2);
  if (mask & (1 << 5)) {
    const color = charColor(cursor.u32(), ctx.colors);
    if (flags & 4 && color) rules.bulletColor = color;
  }
  if (mask & (1 << 11)) {
    const align = cursor.u16();
    rules.align = align === 1 ? 'center' : align === 2 ? 'right' : align === 3 ? 'justify' : 'left';
  }
  if (mask & (1 << 12)) rules.line = cursor.i16();
  if (mask & (1 << 13)) rules.before = cursor.i16();
  if (mask & (1 << 14)) rules.after = cursor.i16();
  if (mask & (1 << 8)) rules.leftMargin = masterToPx(cursor.i16());
  if (mask & (1 << 10)) rules.indent = masterToPx(cursor.i16());
  if (mask & (1 << 15)) cursor.skip(2);
  if (mask & (1 << 20)) cursor.skip(cursor.u16() * 4);
  if (mask & (1 << 16)) cursor.skip(2);
  if (mask & 0xe0000) cursor.skip(2);
  if (mask & (1 << 21)) cursor.skip(2);
  return rules;
}

function characterRules(cursor: Cursor, ctx: TextContext, group?: (index: number) => void): Partial<TextStyle> {
  const mask = cursor.u32();
  const rules: Partial<TextStyle> = {};
  if (mask & 0x3eb7) {
    const flags = cursor.u16();
    group?.((flags >>> 10) & 15);
    if (mask & 1) rules.bold = Boolean(flags & 1);
    if (mask & 2) rules.italic = Boolean(flags & 2);
    if (mask & 4) rules.underline = Boolean(flags & 4);
  }
  const font = mask & (1 << 16) ? ctx.fonts.get(cursor.u16()) : undefined;
  const eastAsian = mask & (1 << 21) ? ctx.fonts.get(cursor.u16()) : undefined;
  const ansi = mask & (1 << 22) ? ctx.fonts.get(cursor.u16()) : undefined;
  const symbol = mask & (1 << 23) ? ctx.fonts.get(cursor.u16()) : undefined;
  if (font || ansi || symbol) rules.font = font ?? ansi ?? symbol;
  if (eastAsian) rules.eastAsianFont = eastAsian;
  if (mask & (1 << 17)) rules.size = Math.max(1, Math.min(4000, cursor.i16())) * 4 / 3;
  if (mask & (1 << 18)) {
    const color = charColor(cursor.u32(), ctx.colors);
    if (color) rules.color = color;
  }
  if (mask & (1 << 19)) rules.baseline = cursor.i16() / 100;
  return rules;
}

export function masterTextStyles(atoms: PptRecord[], ctx: TextContext): MasterTextStyles {
  const resolved: MasterTextStyles = new Map();
  for (const atom of atoms) {
    if (atom.type !== RecordType.TextMasterStyle) continue;
    try {
      const cursor = new Cursor(atom.bytes);
      const count = Math.min(cursor.u16(), 9);
      let previous: TextRules = { paragraph: {}, character: {} };
      for (let index = 0; index < count; index++) {
        const level = atom.instance >= 5 ? cursor.u16() : index;
        const paragraph = paragraphRules(cursor, ctx);
        const character = characterRules(cursor, ctx);
        previous = { paragraph: { ...previous.paragraph, ...paragraph }, character: { ...previous.character, ...character } };
        resolved.set(key([atom.instance, level]), previous);
      }
    } catch (error) {
      if (!(error instanceof RangeError)) throw error;
    }
  }
  return resolved;
}

interface FormatRun<T> { end: number; rules: T }

function styleRuns(text: LegacyText, ctx: TextContext) {
  const paragraphs: FormatRun<ParagraphRules & { level: number }>[] = [];
  const characters: (FormatRun<Partial<TextStyle>> & { group: number; restart?: boolean })[] = [];
  let group = -1, previous = -1;
  if (!text.style?.length) return { paragraphs, characters };
  try {
    const cursor = new Cursor(text.style);
    const length = text.value.length + 1;
    let end = 0;
    // The style counts include the final paragraph mark, which isn't in the text atom.
    while (end < length && cursor.remaining >= 10) {
      const count = cursor.u32();
      if (!count || count > length - end) throw new RangeError(t('PPT 段落长度无效。'));
      const level = cursor.u16();
      end += count;
      paragraphs.push({ end, rules: { ...paragraphRules(cursor, ctx), level } });
    }
    end = 0;
    while (end < length && cursor.remaining >= 8) {
      const count = cursor.u32();
      if (!count || count > length - end) throw new RangeError(t('PPT 文字运行长度无效。'));
      end += count;
      let index = 0;
      const rules = characterRules(cursor, ctx, n => index = n);
      if (index !== previous) {
        // Each change selects the next style entry with this four-bit index.
        group = Math.floor((group + 16 - index) / 16) * 16 + index;
        previous = index;
      }
      characters.push({ end, rules, group });
    }
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    ctx.onUnsupported();
  }
  readExtras(text.extra, text.value, text.style, characters);
  text.layout?.runs.forEach((style, index) => {
    if (characters[index]) Object.assign(characters[index].rules, style);
  });
  return { paragraphs, characters };
}

export function paragraphsOf(text: LegacyText, ctx: TextContext): Paragraph[] {
  const { paragraphs, characters } = styleRuns(text, ctx);
  const title = text.kind === 0 || text.kind === 6;
  const initial: TextStyle = { size: title ? 40 : 24, font: 'Arial', color: ctx.colors[title ? 3 : 1] ?? '#222',
    bold: false, italic: false, underline: false, strike: false };
  let position = 0;
  let pIndex = 0;
  let cIndex = 0;
  const numbering = readNumberStyles(text.style9);
  const result = text.value.split('\r').map((line): Paragraph => {
    while (paragraphs[pIndex] && paragraphs[pIndex].end <= position) pIndex++;
    const local = paragraphs[pIndex]?.rules;
    const level = local?.level ?? 0;
    const master = ctx.styles.get(key([text.kind, level])) ?? ctx.styles.get(key([text.kind, 0]));
    const style: TextStyle = { ...initial, ...master?.character };
    const rules = { ...master?.paragraph, ...local };
    const runs: TextRun[] = [];
    const end = position + line.length;
    while (characters[cIndex] && characters[cIndex].end <= position) cIndex++;
    const first = characters[cIndex];
    const scheme = numbering[first?.group ?? 0];
    // Empty table cells still carry formatting on the paragraph mark.
    if (!line.length) Object.assign(style, characters[cIndex]?.rules);
    while (position < end) {
      while (characters[cIndex] && characters[cIndex].end <= position) cIndex++;
      const stop = Math.min(end, characters[cIndex]?.end ?? end);
      const value = text.value.slice(position, stop).replace(/\x0b/g, '\n').replace(/[\x00-\x08\x0c\x0e-\x1f]/g, '');
      if (value) runs.push({ text: value, style: { ...style, ...characters[cIndex]?.rules } });
      position = stop;
    }
    position = end + 1;
    const indent = rules.leftMargin ?? 0;
    const lineSpacing = rules.line ? rules.line < 0 ? { relative: false, value: masterToPx(-rules.line) }
      : { relative: true, value: rules.line / 100 } : undefined;
    const spacing = (value: number | undefined) => !value ? 0 : value < 0 ? masterToPx(-value) : style.size * value / 100;
    const bullet = rules.bullet ? { text: rules.bulletChar || '•', style: { ...(runs[0]?.style ?? style),
      font: rules.bulletFont ?? runs[0]?.style.font ?? style.font,
      color: rules.bulletColor ?? runs[0]?.style.color ?? style.color } } : undefined;
    const list: Paragraph['list'] = scheme && rules.bullet !== false
      ? { ...scheme, restart: first?.restart } : bullet ? { kind: 'bullet', char: bullet.text } : undefined;
    return { runs, style, bullet, list, level, markerStyle: bullet && { font: bullet.style.font, color: bullet.style.color }, lineSpacing, before: spacing(rules.before), after: spacing(rules.after),
      align: rules.align ?? 'left', indent, rightIndent: 0,
      firstLineIndent: rules.indent === undefined ? 0 : rules.indent - indent };
  });
  return numbering.length ? numberParagraphs(result) : result;
}
