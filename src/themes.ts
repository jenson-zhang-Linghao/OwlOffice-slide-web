import { t } from './i18n';
import { attr, child, children } from './ooxml';
import { themeFont, themeFontPalette, type Theme } from './drawing';
import { hexToRgb, rgbToHex } from './font-colors';
import type { Paragraph } from './model';

export interface ThemePreset {
  name: string;
  title: string;
  body: string;
  chinese: string;
  colors: string[];
}

export const themePresets: ThemePreset[] = [
  { get name() { return t('海蓝'); }, title: 'Aptos Display', body: 'Aptos', chinese: 'Microsoft YaHei',
    colors: ['111B30', 'FFFFFF', '203864', 'EDF3FA', '2764C4', '00A5A5', 'F39442', '725BB2', '5297D5', '70A94E', '175698', '7F4A91'] },
  { get name() { return t('竹影'); }, title: 'Georgia', body: 'Arial', chinese: 'SimSun',
    colors: ['102822', 'FFFFFF', '244B41', 'EDF4EF', '167561', '81A258', 'DCAA56', '4C92A2', 'C06750', '8579A2', '006E69', '74547A'] },
  { get name() { return t('暖砂'); }, title: 'Cambria', body: 'Calibri', chinese: 'Microsoft YaHei',
    colors: ['321F20', 'FFFFFF', '683633', 'FCF0E4', 'C45432', 'E5A238', '984763', '397E83', '729F51', '6D6994', '984328', '833968'] },
  { get name() { return t('暮紫'); }, title: 'Trebuchet MS', body: 'Verdana', chinese: 'Microsoft YaHei',
    colors: ['211C32', 'FFFFFF', '392B5F', 'F1EEFA', '7250BE', 'C74F90', '3F86CB', '39A59A', 'E0A139', 'A85560', '4D4BBC', '93476F'] },
];

export const slots = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'] as const;

export function writeTheme(root: Element, preset: ThemePreset) {
  const elements = child(root, 'themeElements');
  const scheme = child(elements, 'clrScheme');
  const fonts = child(elements, 'fontScheme');
  if (!scheme || !fonts) throw new Error(t('该文稿的主题结构不完整。'));
  for (const node of [root, scheme, fonts]) node.setAttribute('name', preset.name);
  for (const [index, name] of slots.entries()) {
    const slot = child(scheme, name);
    if (!slot) continue;
    const color = slot.ownerDocument.createElementNS(slot.namespaceURI, 'a:srgbClr');
    color.setAttribute('val', preset.colors[index]);
    slot.replaceChildren(color);
  }
  for (const name of ['majorFont', 'minorFont']) {
    const group = child(fonts, name);
    child(group, 'latin')?.setAttribute('typeface', name === 'majorFont' ? preset.title : preset.body);
    child(group, 'ea')?.setAttribute('typeface', preset.chinese);
    children(group, 'font').find(node => attr(node, 'script') === 'Hans')?.setAttribute('typeface', preset.chinese);
  }
}

export type ThemeSlot = typeof slots[number];
export const fontKeys = ['titleLatin', 'titleChinese', 'bodyLatin', 'bodyChinese'] as const;
export type ThemeFontKey = typeof fontKeys[number];

export interface MasterTheme {
  part: string;
  mapping: Map<string, string>;
  fonts: Record<ThemeFontKey, string>;
  colors: Record<ThemeSlot, string>;
}

export function readMasterTheme(part: string, root: Element, theme: Theme): MasterTheme | undefined {
  const elements = child(root, 'themeElements');
  const fonts = child(elements, 'fontScheme');
  const colors = child(elements, 'clrScheme');
  if (!child(fonts, 'majorFont') || !child(fonts, 'minorFont') || !colors) return;
  const palette = {} as MasterTheme['colors'];
  for (const slot of slots) {
    const rgb = theme.colors.get(slot);
    if (!rgb || !child(colors, slot)) return;
    palette[slot] = rgbToHex([rgb[0] * 255, rgb[1] * 255, rgb[2] * 255]);
  }
  return { part, mapping: theme.map, colors: palette, fonts: {
    titleLatin: themeFont(theme, 'majorFont', 'latin') ?? '',
    titleChinese: themeFont(theme, 'majorFont', 'ea', 'zh-CN') ?? '',
    bodyLatin: themeFont(theme, 'minorFont', 'latin') ?? '',
    bodyChinese: themeFont(theme, 'minorFont', 'ea', 'zh-CN') ?? '',
  } };
}

export function themeChanged(original: MasterTheme, current: MasterTheme) {
  return fontKeys.some(k => original.fonts[k] !== current.fonts[k]) ||
    slots.some(k => original.colors[k] !== current.colors[k]);
}

// Retain theme names, unrelated script mappings, effects and unmodified system colors.
export function writeMasterTheme(root: Element, original: MasterTheme, next: MasterTheme) {
  const elements = child(root, 'themeElements');
  const fonts = child(elements, 'fontScheme');
  const colors = child(elements, 'clrScheme');
  const create = (name: string) => root.ownerDocument.createElementNS(root.namespaceURI, 'a:' + name);
  for (const key of fontKeys) {
    if (original.fonts[key] === next.fonts[key]) continue;
    const group = child(fonts, key.startsWith('title') ? 'majorFont' : 'minorFont');
    if (!group) throw new Error(t('该文稿的主题结构不完整。'));
    let face: Element | undefined;
    if (key.endsWith('Latin')) {
      face = child(group, 'latin') ?? group.insertBefore(create('latin'), group.firstChild);
    } else {
      face = children(group, 'font').find(f => attr(f, 'script') === 'Hans');
      if (!face) {
        face = group.insertBefore(create('font'), child(group, 'extLst') ?? null);
        face.setAttribute('script', 'Hans');
      }
    }
    face.setAttribute('typeface', next.fonts[key]);
  }
  for (const slot of slots) {
    if (original.colors[slot] === next.colors[slot]) continue;
    const target = child(colors, slot);
    if (!target) throw new Error(t('该文稿的主题结构不完整。'));
    const rgb = create('srgbClr');
    rgb.setAttribute('val', next.colors[slot].slice(1));
    target.replaceChildren(rgb);
  }
}

// Resolve a pending theme for the levels pane without turning inherited defaults into direct formatting.
export function previewBodyLevels(levels: Paragraph[], before?: MasterTheme, after?: MasterTheme) {
  if (!before || !after || !themeChanged(before, after)) return levels;
  const colors: Theme['colors'] = new Map();
  for (const key of slots) {
    const [r, g, b] = hexToRgb(after.colors[key]);
    colors.set(key, [r / 255, g / 255, b / 255, 1]);
  }
  const palette = themeFontPalette({ colors, map: after.mapping, fonts: [], formats: [] });
  return levels.map(level => {
    const style = { ...level.style };
    if (style.fontRef === '+mj-lt') style.font = after.fonts.titleLatin;
    if (style.fontRef === '+mn-lt') style.font = after.fonts.bodyLatin;
    if (style.eastAsianRef === '+mj-ea') style.eastAsianFont = after.fonts.titleChinese || undefined;
    if (style.eastAsianRef === '+mn-ea') style.eastAsianFont = after.fonts.bodyChinese || undefined;
    const scheme = style.colorScheme;
    if (scheme) {
      const color = scheme.slot === 'tx1' ? palette.automatic : palette.theme.find(c =>
        c.colorScheme?.slot === scheme.slot && c.colorScheme?.shade === scheme.shade);
      if (color) style.color = color.color;
    }
    return { ...level, style };
  });
}
