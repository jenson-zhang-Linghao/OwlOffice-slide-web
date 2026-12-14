export const fontThemeSlots = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const;
export const fontThemeShades = [0, 0.8, 0.6, 0.4, -0.25, -0.5];
const wordTheme = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#5B9BD5', '#ED7D31', '#A5A5A5', '#FFC000', '#4472C4', '#70AD47'];
export const standardFontColors = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0'];

export type FontThemeSlot = typeof fontThemeSlots[number] | 'tx1';
export interface FontColorScheme { slot: FontThemeSlot; shade?: number }
export interface FontColor { color: string; colorScheme?: FontColorScheme }
export interface FontPalette { automatic: FontColor; theme: readonly FontColor[] }
export type Rgb = [number, number, number];

export function normalizeHex(value: string) {
  const match = /^#?([a-f\d]{6})$/i.exec(value.trim());
  return match && `#${match[1].toUpperCase()}`;
}

export function hexToRgb(hex: string): Rgb {
  return [1, 3, 5].map((offset) => parseInt(hex.slice(offset, offset + 2), 16)) as Rgb;
}

export function rgbToHex(rgb: Rgb) {
  return `#${rgb.map((channel) => Math.max(0, Math.min(255, Math.round(channel))).toString(16).padStart(2, '0')).join('').toUpperCase()}`;
}

export function cssToHex(color: string | undefined) {
  if (!color) return undefined;
  const hex = normalizeHex(color);
  if (hex) return hex;
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(color);
  return rgb ? rgbToHex([Number(rgb[1]), Number(rgb[2]), Number(rgb[3])]) : undefined;
}

export function createFontPalette(resolve?: (slot: FontThemeSlot, shade: number) => string | undefined): FontPalette {
  const auto = resolve?.('tx1', 0);
  return { automatic: auto ? { color: auto, colorScheme: { slot: 'tx1' } } : { color: '#000000' },
    theme: fontThemeShades.flatMap((shade) => fontThemeSlots.map((slot, index) => {
      const color = resolve?.(slot, shade);
      if (color) return { color, colorScheme: { slot, shade: shade || undefined } };
      const mixed = hexToRgb(wordTheme[index]).map((channel) => shade >= 0 ? channel + (255 - channel) * shade : channel * (1 + shade));
      return { color: rgbToHex(mixed as Rgb) };
    })) };
}

export const defaultFontPalette = createFontPalette();
