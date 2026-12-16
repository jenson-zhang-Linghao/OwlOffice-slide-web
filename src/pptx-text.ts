import { numberParagraphs, type ListMarker } from './lists';
import type { Paragraph, TextBody, TextStyle } from './model';
import { fontThemeShades, fontThemeSlots, type FontColorScheme } from './font-colors';
import { drawingColor, themeColor, themeFont, type Theme } from './drawing';
import { attr, child, children, emu, isTrue, number, percent } from './ooxml';

function resolveFont(face: string | undefined, theme: Theme, script: 'latin' | 'ea', lang?: string) {
  if (face?.startsWith('+mj')) return themeFont(theme, 'majorFont', script, lang);
  if (face?.startsWith('+mn')) return themeFont(theme, 'minorFont', script, lang);
  return face || undefined;
}

function colorScheme(fill: Element | undefined): FontColorScheme | undefined {
  const scheme = child(fill, 'schemeClr');
  const slot = attr(scheme, 'val');
  if (slot === 'tx1' && !scheme?.children.length) return { slot };
  const themeSlot = fontThemeSlots.find((key) => key === slot);
  if (!themeSlot || !scheme) return;
  if (!scheme.children.length) return { slot: themeSlot };
  const [mod, offset, ...others] = Array.from(scheme.children);
  if (others.length || mod?.localName !== 'lumMod' || (offset && offset.localName !== 'lumOff')) return;
  const shade = offset ? percent(offset, 'val') : percent(mod, 'val') - 1;
  const match = fontThemeShades.find((value) => Math.abs(value - shade) < 0.00001 &&
    Math.abs(percent(mod, 'val') - (1 - Math.abs(value))) < 0.00001);
  return match ? { slot: themeSlot, shade: match } : undefined;
}

function readStyle(node: Element | undefined, base: TextStyle, theme: Theme, text?: string): TextStyle {
  // PowerPoint runs often retain a Latin proofing language when Chinese is entered.
  let lang = attr(node, 'lang');
  if (text && !/^(zh|ja|ko)\b/i.test(lang ?? '')) {
    if (/[\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text)) lang = 'ja';
    else if (/\p{Script=Hangul}/u.test(text)) lang = 'ko';
    else if (/\p{Script=Han}/u.test(text)) lang = 'zh-CN';
  }
  const latin = attr(child(node, 'latin'), 'typeface');
  const eastAsian = attr(child(node, 'ea'), 'typeface');
  const fill = child(node, 'solidFill');
  const color = drawingColor(fill, theme);
  const caps = attr(node, 'cap');
  return {
    size: Math.max(1, number(node, 'sz', base.size * 75) / 75),
    fontRef: latin ? (latin.startsWith('+') ? latin : undefined) : base.fontRef,
    eastAsianRef: eastAsian ? (eastAsian.startsWith('+') ? eastAsian : undefined) : base.eastAsianRef,
    font: resolveFont(latin, theme, 'latin', lang) ?? base.font,
    eastAsianFont: resolveFont(eastAsian || base.eastAsianRef, theme, 'ea', lang) ?? base.eastAsianFont,
    color: color ?? base.color,
    highlight: drawingColor(child(node, 'highlight'), theme) ?? base.highlight,
    colorScheme: color ? colorScheme(fill) : base.colorScheme,
    bold: attr(node, 'b') === undefined ? base.bold : isTrue(attr(node, 'b')),
    italic: attr(node, 'i') === undefined ? base.italic : isTrue(attr(node, 'i')),
    underline: attr(node, 'u') === undefined ? base.underline : attr(node, 'u') !== 'none',
    strike: attr(node, 'strike') === undefined ? base.strike : attr(node, 'strike') !== 'noStrike',
    baseline: percent(node, 'baseline', base.baseline),
    spacing: attr(node, 'spc') === undefined ? base.spacing : number(node, 'spc') / 75,
    kerning: attr(node, 'kern') === undefined ? base.kerning : number(node, 'kern') / 75,
    caps: caps === 'all' || caps === 'small' || caps === 'none' ? caps : base.caps,
  };
}

interface TextOptions {
  fontReference?: Element;
  initialStyle?: Partial<TextStyle>;
  padding?: TextBody['padding'];
  anchor?: string;
  direction?: string;
  clip?: boolean;
  includeEmpty?: boolean;
  resolveLevels?: boolean;
}

export function readText(body: Element | undefined, inherited: Element[], styles: (Element | undefined)[], theme: Theme,
  options: TextOptions = {}): TextBody | undefined {
  const { fontReference } = options;
  const sources = [body, ...inherited.flatMap((shape) => child(shape, 'txBody') ?? [])];
  const properties = sources.map((source) => child(source, 'bodyPr'));
  const get = (name: string) => properties.map((node) => attr(node, name)).find((value) => value !== undefined);
  const padding = (name: string, fallback: number) => {
    const value = get(name);
    return value === undefined ? fallback : emu(Number(value)) || 0;
  };
  const autoFit = properties.map((node) => child(node, 'normAutofit') ?? child(node, 'noAutofit') ?? child(node, 'spAutoFit')).find(Boolean);
  const scale = Math.max(0.01, Math.min(1, percent(autoFit, 'fontScale', 1)));
  const lineReduction = Math.max(0, Math.min(1, percent(autoFit, 'lnSpcReduction')));
  const family = attr(fontReference, 'idx') === 'major' ? 'majorFont' : 'minorFont';
  const referenceColor = drawingColor(fontReference, theme);
  const initial: TextStyle = {
    fontRef: options.initialStyle?.font ? undefined : family === 'majorFont' ? '+mj-lt' : '+mn-lt',
    eastAsianRef: options.initialStyle?.eastAsianFont ? undefined : family === 'majorFont' ? '+mj-ea' : '+mn-ea',
    font: themeFont(theme, family, 'latin') ?? 'Arial', size: 24,
    color: referenceColor ?? themeColor(theme, 'tx1') ?? '#202020',
    colorScheme: referenceColor ? colorScheme(fontReference) : options.initialStyle?.color === undefined ? { slot: 'tx1' } : undefined,
    italic: false, bold: false, underline: false, strike: false,
    ...options.initialStyle,
  };
  const scaleStyle = (style: TextStyle) => ({ ...style, size: style.size * scale,
    spacing: style.spacing === undefined ? undefined : style.spacing * scale,
    kerning: style.kerning === undefined ? undefined : style.kerning * scale });
  const readParagraph = (paragraph: Element | undefined, level?: number): Paragraph => {
    const pPr = child(paragraph, 'pPr');
    const depth = level ?? Math.max(0, Math.min(8, number(pPr, 'lvl')));
    const levelName = `lvl${depth + 1}pPr`;
    const listLevels = (style: Element | undefined) => [child(style, levelName), child(style, 'defPPr')];
    const own = listLevels(child(body, 'lstStyle'));
    const inheritedLevels = sources.slice(1).flatMap((source) => {
      const matching = children(source, 'p').map((item) => child(item, 'pPr')).find((item) => item && number(item, 'lvl') === depth);
      return [...listLevels(child(source, 'lstStyle')), matching];
    });
    const levels = [pPr, ...own, ...inheritedLevels, ...styles.flatMap(listLevels)];
    const base = [...levels].reverse().reduce((style, item) => readStyle(child(item, 'defRPr'), style, theme), initial);
    const find = (name: string) => levels.map((node) => attr(node, name)).find((value) => value !== undefined);
    const element = (name: string) => levels.map((node) => child(node, name)).find(Boolean);
    const alignment = find('algn');
    const space = (name: string) => {
      const spacing = element(name);
      const relative = child(spacing, 'spcPct');
      const points = child(spacing, 'spcPts');
      return points ? { value: number(points, 'val') / 75, relative: false }
        : relative ? { value: percent(relative, 'val'), relative: true } : undefined;
    };
    const paragraphSpace = (name: string) => {
      const spacing = space(name);
      return spacing ? spacing.value * (spacing.relative ? base.size * scale : 1) : 0;
    };
    const lineSpacing = space('lnSpc');
    if (lineSpacing?.relative) lineSpacing.value = Math.max(0, lineSpacing.value - lineReduction);
    const runs = Array.from(paragraph?.children ?? []).flatMap((run) => {
      const field = run.localName === 'fld' ? attr(run, 'type')?.toLowerCase() : undefined;
      const text = run.localName === 'br' ? '\n' : child(run, 't')?.textContent ?? '';
      return text || field ? [{ text, ...(field ? { field } : {}), style: scaleStyle(readStyle(child(run, 'rPr'), base, theme, text)) }] : [];
    });
    const markerSetting = (...names: string[]) => levels.map(level =>
      Array.from(level?.children ?? []).find(node => names.includes(node.localName))).find(Boolean);
    const bulletChoice = markerSetting('buChar', 'buNone', 'buAutoNum', 'buBlip');
    let list: ListMarker | undefined;
    if (bulletChoice?.localName === 'buAutoNum') {
      list = { kind: 'number', type: attr(bulletChoice, 'type') ?? 'arabicPeriod',
        start: Math.max(1, Math.min(32767, Math.floor(number(bulletChoice, 'startAt', 1)))),
        restart: bulletChoice === child(pPr, 'buAutoNum') && attr(bulletChoice, 'startAt') !== undefined };
    } else if (bulletChoice?.localName === 'buChar') list = { kind: 'bullet', char: attr(bulletChoice, 'char') ?? '•' };
    else if (bulletChoice?.localName === 'buBlip') list = { kind: 'image' };
    const bulletBase = runs[0]?.style ?? scaleStyle(base);
    const bulletFont = attr(markerSetting('buFont', 'buFontTx'), 'typeface');
    const bulletColor = drawingColor(markerSetting('buClr', 'buClrTx'), theme);
    const size = markerSetting('buSzPts', 'buSzPct', 'buSzTx');
    const markerStyle: Partial<TextStyle> = {};
    if (bulletFont) markerStyle.font = bulletFont;
    if (bulletColor) markerStyle.color = bulletColor;
    if (size?.localName === 'buSzPts') markerStyle.size = number(size, 'val') / 75 * scale;
    if (size?.localName === 'buSzPct') markerStyle.size = bulletBase.size * percent(size, 'val', 1);
    const defaultStyle = scaleStyle(base);
    return { runs, defaultStyle, style: runs.length ? defaultStyle : scaleStyle(readStyle(child(paragraph, 'endParaRPr'), base, theme)),
      before: paragraphSpace('spcBef'), after: paragraphSpace('spcAft'), lineSpacing,
      indent: emu(Number(find('marL'))) || 0, rightIndent: emu(Number(find('marR'))) || 0,
      firstLineIndent: emu(Number(find('indent'))) || 0, list, level: depth, markerStyle,
      tabs: children(element('tabLst'), 'tab').map((tab) => emu(number(tab, 'pos'))).sort((a, b) => a - b),
      tabSize: emu(Number(find('defTabSz'))) || undefined,
      align: alignment === 'ctr' ? 'center' : alignment === 'r' ? 'right' : alignment === 'dist' ? 'distributed'
        : alignment === 'just' || alignment === 'justLow' ? 'justify' : 'left' };
  };
  const levels = options.resolveLevels ? Array.from({ length: 9 }, (_, i) => readParagraph(undefined, i)) : undefined;
  const paragraphs = numberParagraphs(body ? children(body, 'p').map(p => readParagraph(p)) : levels ?? []);
  if (!paragraphs.length || (!options.includeEmpty && !paragraphs.some((paragraph) => paragraph.runs.length))) return;
  const direction = options.direction ?? get('vert');
  return { paragraphs, levels, direction: direction === 'eaVert' || direction === 'vert' || direction === 'vert270' ? direction : 'horz',
    fontScale: scale, lineReduction, anchor: options.anchor ?? get('anchor') ?? 't', wrap: get('wrap') !== 'none',
    columns: Math.max(1, Math.min(16, Math.trunc(Number(get('numCol'))) || 1)),
    columnGap: Math.max(0, emu(Number(get('spcCol'))) || 0), rtlColumns: isTrue(get('rtlCol')),
    clip: options.clip ?? (get('vertOverflow') === 'clip' || get('horzOverflow') === 'clip'),
    padding: options.padding ?? [padding('tIns', 4.8), padding('rIns', 9.6), padding('bIns', 4.8), padding('lIns', 9.6)] };
}
