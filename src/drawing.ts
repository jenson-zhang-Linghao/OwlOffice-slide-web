import type { Fill, ImageFill, Insets, LineEnd, OuterEffect, Stroke } from './model';
import { createFontPalette, rgbToHex } from './font-colors';
import { patternPresets } from './paint-fill';
import { attr, child, children, emu, isTrue, number, percent, PptxPackage, relationshipId } from './ooxml';

type Color = [red: number, green: number, blue: number, opacity: number];
const colorChoices = new Set(['schemeClr', 'srgbClr', 'scrgbClr', 'hslClr', 'sysClr', 'prstClr']);
type FontKind = 'majorFont' | 'minorFont';

export interface Theme {
  colors: Map<string, Color>;
  map: Map<string, string>;
  fonts: Element[];
  formats: { element: Element; part: string }[];
}

const baseColors = { dk1: '000000', lt1: 'FFFFFF', dk2: '233447', lt2: 'ECE9E0' };
const baseMap = { bg1: 'lt1', bg2: 'lt2', tx1: 'dk1', tx2: 'dk2' };
const clamp = (value: number) => Math.max(0, Math.min(1, value));
const toSrgb = (linear: number) => linear <= 0.0031308 ? linear * 12.92 : 1.055 * linear ** (1 / 2.4) - 0.055;
const toLinear = (channel: number) => channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4;

function hslToRgb(hue: number, saturation: number, lightness: number): [number, number, number] {
  const s = clamp(saturation);
  const l = clamp(lightness);
  const amplitude = s * Math.min(l, 1 - l);
  const h = ((hue % 1) + 1) % 1;
  const channel = (phase: number) => {
    const k = (phase + h * 12) % 12;
    return l - amplitude * Math.max(-1, Math.min(k - 3, 9 - k, 1));
  };
  return [channel(0), channel(8), channel(4)];
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const chroma = max - min;
  const lightness = (max + min) / 2;
  if (!chroma) return [0, 0, lightness];
  const hue = max === r ? (g - b) / chroma : max === g ? 2 + (b - r) / chroma : 4 + (r - g) / chroma;
  return [((hue / 6) + 1) % 1, chroma / (1 - Math.abs(2 * lightness - 1)), lightness];
}

function hexColor(hex: string | undefined): Color | undefined {
  if (!hex || !/^[a-f\d]{6}$/i.test(hex)) return;
  return [parseInt(hex.slice(0, 2), 16) / 255, parseInt(hex.slice(2, 4), 16) / 255,
    parseInt(hex.slice(4, 6), 16) / 255, 1];
}

function resolveColor(node: Element | undefined, theme: Theme, placeholder?: Color): Color | undefined {
  const value = attr(node, 'val');
  let initial: Color | undefined;
  switch (node?.localName) {
    case 'schemeClr':
      if (value) initial = value === 'phClr' ? placeholder : theme.colors.get(theme.map.get(value) ?? value);
      break;
    case 'srgbClr': initial = hexColor(value); break;
    case 'sysClr': initial = hexColor(attr(node, 'lastClr')); break;
    case 'hslClr':
      initial = [...hslToRgb(number(node, 'hue') / 21600000, percent(node, 'sat'), percent(node, 'lum')), 1];
      break;
    case 'scrgbClr': {
      initial = [toSrgb(percent(node, 'r')), toSrgb(percent(node, 'g')), toSrgb(percent(node, 'b')), 1];
      break;
    }
  }
  if (!initial || !node) return;
  let [r, g, b, alpha] = initial;
  for (const transform of node.children) {
    const amount = percent(transform, 'val');
    switch (transform.localName) {
      case 'alpha': alpha = amount; break;
      case 'alphaMod': alpha *= amount; break;
      case 'alphaOff': alpha += amount; break;
      case 'tint':
        [r, g, b] = [r, g, b].map((channel) => toSrgb(1 - (1 - toLinear(channel)) * amount));
        break;
      case 'shade':
        [r, g, b] = [r, g, b].map((channel) => toSrgb(toLinear(channel) * amount));
        break;
      case 'lum':
      case 'lumMod':
      case 'lumOff':
      case 'sat':
      case 'satMod':
      case 'satOff':
      case 'hue':
      case 'hueMod':
      case 'hueOff': {
        const values = rgbToHsl(r, g, b);
        const name = transform.localName;
        const index = name.startsWith('hue') ? 0 : name.startsWith('sat') ? 1 : 2;
        const supplied = index === 0 && !name.endsWith('Mod') ? number(transform, 'val') / 21600000 : amount;
        values[index] = name.endsWith('Mod') ? values[index] * supplied
          : name.endsWith('Off') ? values[index] + supplied : supplied;
        [r, g, b] = hslToRgb(...values);
        break;
      }
    }
    [r, g, b, alpha] = [r, g, b, alpha].map(clamp);
  }
  return [r, g, b, alpha];
}

function cssColor(value: Color | undefined) {
  if (!value) return;
  const [r, g, b, alpha] = value;
  return `rgba(${[r, g, b].map((channel) => Math.round(clamp(channel) * 255)).join(',')},${clamp(alpha)})`;
}

export function drawingColor(container: Element | undefined, theme: Theme, placeholder?: Color) {
  const color = Array.from(container?.children ?? []).find((node) => colorChoices.has(node.localName));
  return cssColor(resolveColor(color, theme, placeholder));
}

export function themeColor(theme: Theme, key: string) {
  return cssColor(theme.colors.get(theme.map.get(key) ?? key));
}

export function themeFontPalette(theme: Theme) {
  return createFontPalette((slot, shade) => {
    const color = theme.colors.get(theme.map.get(slot) ?? slot);
    if (!color) return;
    const [r, g, b] = color;
    if (!shade) return rgbToHex([r * 255, g * 255, b * 255]);
    const [hue, saturation, lightness] = rgbToHsl(r, g, b);
    const adjusted = shade < 0 ? lightness * (1 + shade) : lightness * (1 - shade) + shade;
    const [red, green, blue] = hslToRgb(hue, saturation, adjusted);
    return rgbToHex([red * 255, green * 255, blue * 255]);
  });
}

interface ThemePart { root: Element; part: string }

export function readTheme(parts: ThemePart[], master: Element | undefined, layout: Element | undefined, slide?: Element): Theme {
  const masterMap = new Map(Object.entries(baseMap));
  for (const attribute of Array.from(child(master, 'clrMap')?.attributes ?? [])) masterMap.set(attribute.localName, attribute.value);
  let map = new Map(masterMap);
  for (const source of [layout, slide]) {
    const override = child(source, 'clrMapOvr');
    if (child(override, 'masterClrMapping')) map = new Map(masterMap);
    for (const attribute of Array.from(child(override, 'overrideClrMapping')?.attributes ?? [])) {
      map.set(attribute.localName, attribute.value);
    }
  }
  const colors = new Map(Object.entries(baseColors).map(([name, hex]) => [name, hexColor(hex)!]));
  const theme: Theme = { colors, map, fonts: [], formats: [] };
  for (const { root, part } of parts) {
    const elements = child(root, 'themeElements') ?? root;
    for (const entry of child(elements, 'clrScheme')?.children ?? []) {
      const value = resolveColor(entry.firstElementChild ?? undefined, theme);
      if (value) colors.set(entry.localName, value);
    }
    const fonts = child(elements, 'fontScheme');
    const format = child(elements, 'fmtScheme');
    if (fonts) theme.fonts.unshift(fonts);
    if (format) theme.formats.unshift({ element: format, part });
  }
  return theme;
}

const eastAsianScripts: Record<string, string> = { zh: 'Hans', 'zh-tw': 'Hant', 'zh-hk': 'Hant', 'zh-mo': 'Hant', ja: 'Jpan', ko: 'Hang' };

export function themeFont(theme: Theme, kind: FontKind, script: 'latin' | 'ea', lang?: string) {
  const language = lang?.toLowerCase() ?? '';
  const match = language.startsWith('zh-hant') ? 'Hant'
    : eastAsianScripts[language] ?? eastAsianScripts[language.split('-')[0]];
  for (const scheme of theme.fonts) {
    const group = child(scheme, kind);
    const face = attr(child(group, script), 'typeface');
    if (script === 'ea') {
      // A run can contain Chinese text even if its proofing language is English.
      const tag = match ?? (!face ? 'Hans' : undefined);
      const local = tag && children(group, 'font').find(font => attr(font, 'script') === tag);
      if (local && attr(local, 'typeface')) return attr(local, 'typeface');
    }
    if (face) return face;
  }
  return script === 'latin' ? 'Arial' : undefined;
}

const fillNames = new Set(['solidFill', 'gradFill', 'blipFill', 'noFill', 'pattFill', 'grpFill']);
export function drawingFillNode(node: Element | undefined) {
  return Array.from(node?.children ?? []).find((item) => fillNames.has(item.localName));
}

// Fill style indexes start at 1, and the separate background list starts at 1001.
function themeStyle(theme: Theme, list: string, index: number) {
  for (const format of theme.formats) {
    const element = child(format.element, list)?.children[index - 1];
    if (element) return { element, part: format.part };
  }
  return undefined;
}

function insets(node: Element | undefined): Insets {
  return [percent(node, 'l'), percent(node, 't'), percent(node, 'r'), percent(node, 'b')];
}

export async function readImageFill(fill: Element, pack: PptxPackage, part: string): Promise<ImageFill | undefined> {
  const blip = child(fill, 'blip');
  if (!blip) return;
  const svg = blip.getElementsByTagNameNS('http://schemas.microsoft.com/office/drawing/2016/SVG/main', 'svgBlip')[0];
  const relationships = await pack.relationships(part);
  for (const source of [svg, blip]) {
    const relationship = source && relationships.get(relationshipId(source, 'embed') ?? '');
    const image = relationship?.type === 'image' ? await pack.image(relationship.target) : undefined;
    if (!image || !relationship) continue;
    const tile = child(fill, 'tile');
    // Only offer editing for bitmap fills we can reproduce without dropping effects.
    const editable = !tile && !svg && /\.(png|jpe?g)$/i.test(relationship.target)
      && Array.from(blip.children).every(item => item.localName === 'alphaModFix' || item.localName === 'extLst');
    return { kind: 'image', image, mediaPart: editable ? relationship.target : undefined,
      opacity: Math.max(0, Math.min(1, percent(child(blip, 'alphaModFix'), 'amt', 1))), crop: insets(child(fill, 'srcRect')), inset: insets(child(child(fill, 'stretch'), 'fillRect')),
      tile: tile && { scaleX: percent(tile, 'sx', 1), scaleY: percent(tile, 'sy', 1),
        x: emu(number(tile, 'tx')), y: emu(number(tile, 'ty')),
        alignment: attr(tile, 'algn') ?? 'tl', flip: attr(tile, 'flip') ?? 'none' } };
  }
}

interface FillContext { pack: PptxPackage; theme: Theme; onUnsupported: () => void }

export async function readFill(direct: Element | undefined, reference: Element | undefined, part: string, ctx: FillContext): Promise<Fill | undefined> {
  const { theme, pack } = ctx;
  const index = number(reference, 'idx');
  const referenced = !direct && index > 0 && index !== 1000;
  const style = !referenced ? undefined : index > 1000
    ? themeStyle(theme, 'bgFillStyleLst', index - 1000) : themeStyle(theme, 'fillStyleLst', index);
  const fill = direct ?? style?.element;
  const placeholder = resolveColor(reference?.firstElementChild ?? undefined, theme);
  if (!fill || fill.localName === 'noFill') {
    const color = !fill && referenced ? cssColor(placeholder) : undefined;
    return color ? { kind: 'solid', color } : undefined;
  }
  if (fill.localName === 'solidFill') {
    const color = drawingColor(fill, theme, placeholder);
    if (color) return { kind: 'solid', color };
  }
  if (fill.localName === 'gradFill') {
    const fixed = ['0', 'false'].includes(attr(fill, 'rotWithShape') ?? '');
    const line = child(fill, 'lin');
    const path = child(fill, 'path');
    const stops = children(child(fill, 'gsLst'), 'gs').flatMap((stop) => {
      const color = drawingColor(stop, theme, placeholder);
      return color ? [{ offset: clamp(percent(stop, 'pos')), color }] : [];
    });
    if (line && stops.length >= 2) return { kind: 'linear', fixed, stops,
      angle: number(line, 'ang') * Math.PI / 10800000, scaled: isTrue(attr(line, 'scaled')) };
    const pathKind = attr(path, 'path');
    if (path && (pathKind === 'circle' || pathKind === 'rect') && stops.length >= 2) {
      const focus = child(path, 'fillToRect');
      return { kind: 'path', path: pathKind, fixed, stops, focus: focus ? insets(focus).map(clamp) as Insets : [0.5, 0.5, 0.5, 0.5] };
    }
  }
  if (fill.localName === 'pattFill') {
    const preset = attr(fill, 'prst');
    if (preset && patternPresets.has(preset)) return { kind: 'pattern', preset,
      foreground: drawingColor(child(fill, 'fgClr'), theme, placeholder) ?? '#000',
      background: drawingColor(child(fill, 'bgClr'), theme, placeholder) ?? '#fff' };
  }
  if (fill.localName === 'blipFill') {
    const image = await readImageFill(fill, pack, style?.part ?? part);
    if (image) return image;
  }
  ctx.onUnsupported();
}

export function readEffects(properties: (Element | undefined)[], reference: Element | undefined, theme: Theme): OuterEffect[] | undefined {
  const index = number(reference, 'idx');
  const style = index > 0 ? themeStyle(theme, 'effectStyleLst', index)?.element : undefined;
  const list = [...properties, style].map((node) => child(node, 'effectLst') ?? child(node, 'effectDag')).find(Boolean);
  const placeholder = index > 0 ? resolveColor(reference?.firstElementChild ?? undefined, theme) : undefined;
  const effects = Array.from(list?.children ?? []).flatMap((effect): OuterEffect[] => {
    if (effect.localName !== 'outerShdw' && effect.localName !== 'glow') return [];
    const color = drawingColor(effect, theme, placeholder);
    if (!color) return [];
    if (effect.localName === 'glow') return [{ color, blur: emu(number(effect, 'rad')), x: 0, y: 0, rotate: true }];
    const direction = number(effect, 'dir') * Math.PI / 10800000;
    const distance = emu(number(effect, 'dist'));
    return [{ color, blur: emu(number(effect, 'blurRad')), x: Math.cos(direction) * distance,
      y: Math.sin(direction) * distance, rotate: !['0', 'false'].includes(attr(effect, 'rotWithShape') ?? '') }];
  });
  return effects.length ? effects : undefined;
}

const dashPresets: Record<string, number[]> = {
  dot: [1, 3], dash: [3, 3], lgDash: [8, 3], dashDot: [3, 3, 1, 3],
  lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDot: [1, 1],
  sysDash: [3, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

export function readStroke(lines: (Element | undefined)[], reference: Element | undefined, theme: Theme): Stroke | undefined {
  const index = number(reference, 'idx');
  const style = index > 0 ? themeStyle(theme, 'lnStyleLst', index)?.element : undefined;
  const candidates = [...lines, style];
  const fill = candidates.map(drawingFillNode).find(Boolean);
  const placeholder = index > 0 ? resolveColor(reference?.firstElementChild ?? undefined, theme) : undefined;
  const color = fill ? drawingColor(fill, theme, placeholder) : cssColor(placeholder);
  if (!color) return;
  const firstAttr = (name: string) => candidates.map((line) => attr(line, name)).find((value) => value !== undefined);
  const preset = candidates.map((line) => child(line, 'prstDash') ?? child(line, 'custDash')).find(Boolean);
  const width = emu(Number(firstAttr('w') ?? 9525));
  const dash = preset?.localName === 'custDash' ? children(preset, 'ds').flatMap((step) => [percent(step, 'd'), percent(step, 'sp')])
    : dashPresets[attr(preset, 'val') ?? ''] ?? [];
  const cap = firstAttr('cap');
  const end = (name: string): LineEnd | undefined => {
    const node = candidates.map((line) => child(line, name)).find(Boolean);
    const type = attr(node, 'type');
    if (type !== 'triangle' && type !== 'stealth' && type !== 'diamond' && type !== 'oval' && type !== 'arrow') return;
    const size = (value: string | undefined) => value === 'sm' ? 2 : value === 'lg' ? 5 : 3;
    return { type, length: size(attr(node, 'len')), width: size(attr(node, 'w')) };
  };
  return { color, width, cap: cap === 'rnd' ? 'round' : cap === 'sq' ? 'square' : 'butt',
    dash: dash.map((length) => Math.max(0, length * width)), start: end('headEnd'), end: end('tailEnd') };
}
