import type { Paragraph, TextStyle } from './model';

export type ListMarker =
  | { kind: 'bullet'; char: string }
  | { kind: 'number'; type: string; start?: number; restart?: boolean }
  | { kind: 'image' };

const step = 32;

export function canIndent(p: Paragraph, delta: number) {
  return delta > 0 ? (p.level ?? 0) < 8 : Boolean(p.level || p.indent + Math.min(p.firstLineIndent, 0) > 0);
}

export function changeList(p: Paragraph, marker?: ListMarker | null, delta?: number): Paragraph {
  let { indent, firstLineIndent, level = 0 } = p;
  if (delta && canIndent(p, delta)) {
    level = Math.max(0, Math.min(8, level + delta));
    indent = Math.max(0, -firstLineIndent, indent + step * delta);
  }
  if (marker === undefined) return { ...p, indent, level };
  if (marker && !p.list) {
    indent += step;
    firstLineIndent = -step;
  } else if (!marker && p.list) {
    indent = Math.max(0, indent + Math.min(0, firstLineIndent));
    firstLineIndent = 0;
  }
  return { ...p, indent, firstLineIndent, level, list: marker, bullet: undefined, markerStyle: undefined };
}

function numberLabel(type: string, value: number) {
  let label = String(value);
  if (type.startsWith('alpha')) {
    label = String.fromCharCode(65 + (value - 1) % 26).repeat(Math.ceil(value / 26));
    if (type.startsWith('alphaLc')) label = label.toLowerCase();
  }
  if (type.endsWith('ParenBoth')) return `(${label})`;
  if (type.endsWith('ParenR')) return `${label})`;
  return type.endsWith('Plain') ? label : `${label}.`;
}

// Recompute labels after inserting, deleting or changing the level of any paragraph.
export function numberParagraphs(paragraphs: Paragraph[]): Paragraph[] {
  const counters = new Map<number, { type: string; value: number }>();
  return paragraphs.map(p => {
    const { level = 0, list } = p;
    for (const key of counters.keys()) if (key > level) counters.delete(key);
    let text: string | undefined;
    if (list?.kind === 'number') {
      const last = counters.get(level);
      const value = last?.type === list.type && !list.restart ? last.value + 1 : list.start ?? 1;
      counters.set(level, { type: list.type, value });
      if (/^(arabic|alpha)/.test(list.type)) text = numberLabel(list.type, value);
    } else {
      counters.delete(level);
      if (list?.kind === 'bullet') text = list.char;
    }
    if (!text || !p.runs.length) return p.bullet ? { ...p, bullet: undefined } : p;
    const base = p.runs[0]?.style ?? p.style;
    const style: TextStyle = { ...base, ...p.markerStyle, underline: false, strike: false, baseline: 0 };
    return { ...p, bullet: { text, style } };
  });
}
