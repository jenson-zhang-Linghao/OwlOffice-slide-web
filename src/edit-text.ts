import type { Paragraph, TextBody, TextStyle } from './model';

interface Run<R> { text: string; format?: R; softBreak?: boolean }
export interface TextLine<P, R> { source?: P; runs: Run<R>[] }
interface TextRange { start: number; end: number }
export type RunStyle = Partial<TextStyle> & { reset?: true };

export function mergeRunStyles(current: TextStyle, patch: Omit<RunStyle, 'reset'> & { reset?: never }): TextStyle;
export function mergeRunStyles(current: RunStyle | undefined, patch: RunStyle): RunStyle;
export function mergeRunStyles(current: RunStyle | undefined, patch: RunStyle): RunStyle {
  if (patch.reset) return patch;
  const merged = { ...current, ...patch };
  if (patch.font && !patch.fontRef) delete merged.fontRef;
  if (patch.eastAsianFont && !patch.eastAsianRef) delete merged.eastAsianRef;
  return merged;
}

export type BodyStyle = Partial<Pick<TextBody, 'direction' | 'columns' | 'columnGap'>> & { anchor?: 't' | 'ctr' | 'b' };
export type ParagraphStyle = Partial<Pick<Paragraph, 'align' | 'lineSpacing' | 'list' | 'before' | 'after'>> & { indentStep?: -1 | 1 };
export interface TextChange extends TextRange { text: string; softBreak?: boolean; typingStyle?: RunStyle }
export interface TextFormat extends TextRange { run?: RunStyle; paragraph?: ParagraphStyle; body?: BodyStyle }
export type TextEdit = TextChange | TextFormat;

type Token<P, R> = ({ kind: 'run' } & Run<R>) | { kind: 'paragraph'; text: '\n'; source?: P };

export function joinText<P, R>(lines: TextLine<P, R>[]) {
  return lines.map(({ runs }) => runs.map(({ text }) => text).join('')).join('\n');
}

export function changedRange(previous: string, value: string): TextChange {
  const before = Array.from(previous);
  const after = Array.from(value);
  let start = 0;
  while (start < before.length && before[start] === after[start]) start++;
  let end = 0;
  while (end < Math.min(before.length, after.length) - start && before.at(-1 - end) === after.at(-1 - end)) end++;
  return { start: before.slice(0, start).join('').length, end: previous.length - before.slice(before.length - end).join('').length,
    text: after.slice(start, after.length - end).join('') };
}

export function replaceText<P, R>(lines: TextLine<P, R>[], change: TextChange,
  applyTyping?: (format: R | undefined, patch: RunStyle, source: P | undefined) => R): TextLine<P, R>[] {
  const { start: left, end: right, text, softBreak } = change;
  let offset = 0;
  let source = lines[0]?.source;
  let format: R | undefined;
  const prefix: Token<P, R>[] = [];
  const suffix: Token<P, R>[] = [];
  const trim = (token: Token<P, R>) => {
    const next = offset + token.text.length;
    if (next <= left) {
      if (token.kind === 'paragraph') { source = token.source; format = undefined; }
      else format = token.format;
      prefix.push(token);
    } else if (token.kind === 'run' && offset <= left) {
      if (offset < left || left !== right || !format) format = token.format;
      if (offset < left) prefix.push({ ...token, text: token.text.slice(0, left - offset) });
    }
    if (right <= offset) suffix.push(token);
    else if (right < next && token.kind === 'run') suffix.push({ ...token, text: token.text.slice(right - offset) });
    offset = next;
  };
  for (const [index, line] of lines.entries()) {
    if (index) trim({ kind: 'paragraph', text: '\n', source: line.source });
    for (const run of line.runs) trim({ kind: 'run', ...run });
  }
  if (change.typingStyle && applyTyping) format = applyTyping(format, change.typingStyle, source);

  const result: TextLine<P, R>[] = [{ source: lines[0]?.source, runs: [] }];
  const append = (token: Token<P, R>) => {
    if (token.kind === 'paragraph') result.push({ source: token.source, runs: [] });
    else if (token.text) {
      const runs = result.at(-1)!.runs;
      const last = runs.at(-1);
      if (last && last.format === token.format && !last.softBreak && !token.softBreak) last.text += token.text;
      else runs.push({ text: token.text, format: token.format, softBreak: token.softBreak });
    }
  };
  prefix.forEach(append);
  if (softBreak) append({ kind: 'run', text: '\n', format, softBreak: true });
  else text.split('\n').forEach((line, index) => {
    if (index) append({ kind: 'paragraph', text: '\n', source });
    append({ kind: 'run', text: line, format });
  });
  suffix.forEach(append);
  return result;
}

export function formatText<P, R>(lines: TextLine<P, R>[], edit: TextFormat,
  applyRun: (format: R | undefined, patch: RunStyle, source: P | undefined) => R,
  applyParagraph: (source: P | undefined, edit: TextFormat) => P): TextLine<P, R>[] {
  let offset = 0;
  return lines.map(({ source, runs }) => {
    const start = offset;
    const end = start + runs.reduce((sum, run) => sum + run.text.length, 0);
    offset = end + 1;
    const selected = edit.start === edit.end ? edit.start >= start && edit.start <= end
      : edit.start <= end && edit.end > start;
    if (!selected) return { source, runs };
    let offsetWithinParagraph = start;
    const next = !edit.run ? runs : runs.flatMap((run) => {
      const base = offsetWithinParagraph;
      offsetWithinParagraph += run.text.length;
      const left = Math.max(0, edit.start - base);
      const right = Math.min(run.text.length, edit.end - base);
      if (right <= left) return [run];
      return [
        ...(left ? [{ ...run, text: run.text.slice(0, left) }] : []),
        { ...run, text: run.text.slice(left, right), format: applyRun(run.format, edit.run!, source) },
        ...(right < run.text.length ? [{ ...run, text: run.text.slice(right) }] : []),
      ];
    });
    const applyDefaults = !runs.length && edit.run;
    return { source: edit.paragraph || applyDefaults ? applyParagraph(source, { ...edit, run: applyDefaults || undefined }) : source, runs: next };
  });
}
