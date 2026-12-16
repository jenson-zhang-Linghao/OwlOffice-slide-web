import type { Paragraph, TextStyle } from './model';
import type { EditableSlide } from './edit-session';
import { mergeRunStyles } from './edit-text';

export function changeBodyLevel(master: EditableSlide, index: number, level: Paragraph) {
  const levels = master.bodyLevels;
  if (master.design?.kind !== 'master' || !levels?.[index] || levels[index] === level) return master;
  const updated = levels.slice();
  updated[index] = level;
  return { ...master, bodyLevels: updated };
}

// Serialize just the changes. Writing resolved theme fonts or colors as local values
// would stop later master edits from reaching the paragraphs that inherit them.
export function runOverrides(base: TextStyle, style: TextStyle): Partial<TextStyle> {
  const patch: Partial<TextStyle> = {};
  for (const key of ['size', 'bold', 'italic', 'underline', 'strike', 'baseline', 'spacing', 'kerning', 'caps', 'highlight'] as const) {
    if (style[key] !== base[key]) Object.assign(patch, { [key]: style[key] });
  }
  if (style.font !== base.font || style.fontRef !== base.fontRef) {
    patch.font = style.font;
    patch.fontRef = style.fontRef;
  }
  if (style.eastAsianFont !== base.eastAsianFont || style.eastAsianRef !== base.eastAsianRef) {
    patch.eastAsianFont = style.eastAsianFont;
    patch.eastAsianRef = style.eastAsianRef;
  }
  if (style.color !== base.color || style.colorScheme?.slot !== base.colorScheme?.slot ||
      style.colorScheme?.shade !== base.colorScheme?.shade) {
    patch.color = style.color;
    patch.colorScheme = style.colorScheme;
  }
  return patch;
}

export function sameList(a: Paragraph['list'], b: Paragraph['list']) {
  if (!a || !b) return !a && !b;
  if (a.kind === 'bullet') return b.kind === 'bullet' && a.char === b.char;
  if (a.kind === 'number') return b.kind === 'number' && a.type === b.type && a.start === b.start && a.restart === b.restart;
  return b.kind === 'image';
}

export function withBodyLevel(paragraph: Paragraph, previous: Paragraph, levels: Paragraph[]): Paragraph {
  const from = levels[previous.level ?? 0], to = levels[paragraph.level ?? 0];
  if (!from || !to || from === to) return paragraph;
  const inherit = (style: TextStyle) => mergeRunStyles(to.style, runOverrides(from.style, style));
  const next = { ...paragraph, defaultStyle: inherit(previous.defaultStyle ?? previous.style),
    style: inherit(paragraph.style), runs: paragraph.runs.map(run => ({ ...run, style: inherit(run.style) })) };
  if (sameList(previous.list, from.list)) {
    next.list = to.list;
    next.markerStyle = to.markerStyle;
  }
  for (const key of ['indent', 'firstLineIndent', 'before', 'after', 'rightIndent'] as const) {
    next[key] = previous[key] === from[key] ? to[key] : previous[key];
  }
  if (previous.align === from.align) next.align = to.align;
  if (previous.lineSpacing?.value === from.lineSpacing?.value &&
    previous.lineSpacing?.relative === from.lineSpacing?.relative) next.lineSpacing = to.lineSpacing;
  return next;
}
