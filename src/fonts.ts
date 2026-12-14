// Keep the font catalog, point sizes and platform fallbacks aligned with the online Word editor.
import type { TextStyle } from './model';

export const CHINESE_FONTS = [
  '宋体',
  '新宋体',
  '黑体',
  '楷体',
  '仿宋',
  '微软雅黑',
  '等线',
  '等线 Light',
  '华文宋体',
  '华文黑体',
  '华文楷体',
  '华文仿宋',
  '华文中宋',
  '华文细黑',
  '华文行楷',
  '华文隶书',
  '华文琥珀',
  '华文新魏',
  '幼圆',
  '隶书',
  '方正舒体',
  '方正姚体',
  '苹方',
  '冬青黑体',
  'PingFang SC',
  'Songti SC',
  'Heiti SC',
  'Kaiti SC',
  'Hiragino Sans GB',
  'Hiragino Mincho ProN',
  'STSong',
  'STKaiti',
  'STFangsong',
  'STHeiti',
  'Yuanti SC',
  'Xingkai SC',
  'Libian SC',
  'Wawati SC',
  'Hannotate SC',
  'HanziPen SC',
  'Lantinghei SC',
  'Baoli SC',
] as const;

export const LATIN_FONTS = [
  'Times New Roman',
  'Times',
  'Georgia',
  'Cambria',
  'Palatino',
  'Palatino Linotype',
  'Garamond',
  'Baskerville',
  'Cochin',
  'Didot',
  'Arial',
  'Arial Black',
  'Arial Unicode MS',
  'Calibri',
  'Aptos',
  'Helvetica',
  'Helvetica Neue',
  'Verdana',
  'Tahoma',
  'Trebuchet MS',
  'Century Gothic',
  'Gill Sans',
  'Futura',
  'Optima',
  'Segoe UI',
  'Franklin Gothic Medium',
  'Comic Sans MS',
  'Impact',
  'Courier New',
  'Courier',
  'Consolas',
  'Menlo',
  'Monaco',
  'Andale Mono',
  'Lucida Grande',
  'Lucida Console',
] as const;

export const fontPointSizes = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72] as const;

const GENERIC_FAMILIES = new Set(['serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui']);

/** Word 中文名在 macOS 上并不存在，需落到系统里真正有的字体。 */
const FONT_STACKS: Record<string, readonly string[]> = {
  宋体: ['SimSun', '宋体', 'Songti SC', 'STSong', 'serif'],
  新宋体: ['NSimSun', '新宋体', 'SimSun', 'Songti SC', 'STSong', 'serif'],
  黑体: ['Heiti SC', 'STHeiti', 'SimHei', '黑体', 'sans-serif'],
  楷体: ['Kaiti SC', 'STKaiti', 'KaiTi', '楷体', 'serif'],
  仿宋: ['STFangsong', 'FangSong', '仿宋', 'serif'],
  仿宋_GB2312: ['仿宋_GB2312', 'FangSong_GB2312', 'FangSong', 'STFangsong', 'Songti SC', 'serif'],
  微软雅黑: ['Microsoft YaHei UI', 'Microsoft YaHei', 'PingFang SC', 'Hiragino Sans GB', '微软雅黑', 'sans-serif'],
  等线: ['DengXian', 'PingFang SC', 'Source Han Sans SC', 'Noto Sans SC', '等线', 'sans-serif'],
  '等线 Light': ['DengXian Light', 'PingFang SC', '等线 Light', 'sans-serif'],
  华文宋体: ['STSong', 'Songti SC', '华文宋体', 'serif'],
  华文黑体: ['STHeiti', 'Heiti SC', '华文黑体', 'sans-serif'],
  华文楷体: ['STKaiti', 'Kaiti SC', '华文楷体', 'serif'],
  华文仿宋: ['STFangsong', 'FangSong', '华文仿宋', 'serif'],
  华文中宋: ['STZhongsong', 'Songti SC', '华文中宋', 'serif'],
  华文细黑: ['STXihei', 'Heiti SC', 'PingFang SC', '华文细黑', 'sans-serif'],
  华文行楷: ['STXingkai', 'Xingkai SC', '华文行楷', 'cursive'],
  华文隶书: ['STLiti', 'Libian SC', '华文隶书', 'serif'],
  华文琥珀: ['STHupo', '华文琥珀', 'cursive'],
  华文新魏: ['STXinwei', '华文新魏', 'cursive'],
  幼圆: ['YouYuan', 'Yuanti SC', '幼圆', 'sans-serif'],
  隶书: ['LiSu', 'Libian SC', 'STLiti', '隶书', 'serif'],
  方正舒体: ['FZShuTi', 'STXingkai', 'Xingkai SC', '方正舒体', 'cursive'],
  方正姚体: ['FZYaoTi', '方正姚体', 'sans-serif'],
  苹方: ['PingFang SC', '苹方', 'sans-serif'],
  冬青黑体: ['Hiragino Sans GB', '冬青黑体', 'sans-serif'],
  Calibri: ['Calibri', 'Carlito', 'Helvetica Neue', 'Arial', 'sans-serif'],
  Aptos: ['Aptos', 'Calibri', 'Carlito', 'Helvetica Neue', 'Arial', 'sans-serif'],
  Cambria: ['Cambria', 'Caladea', 'Georgia', 'serif'],
  'Segoe UI': ['Segoe UI', 'Helvetica Neue', 'Arial', 'sans-serif'],
  Consolas: ['Consolas', 'Menlo', 'Monaco', 'monospace'],
  'Courier New': ['Courier New', 'Courier', 'monospace'],
};
const fallbackStacks = new Map(Object.entries(FONT_STACKS).map(([family, fonts]) => [family, fonts.map(quoteFont).join(', ')]));

export const eastAsianCharacter = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff01-\uff60]/u;

export function fontFamilyForText(style: TextStyle, text: string) {
  return eastAsianCharacter.test(text) ? style.eastAsianFont ?? style.font : style.font;
}

export function fontStack(family: string) {
  const name = family.trim();
  const key = name.toLowerCase() === 'simsun' ? '宋体' : name.toLowerCase() === 'nsimsun' ? '新宋体' : name;
  return fallbackStacks.get(key) ?? quoteFont(name || 'Arial');
}

function quoteFont(font: string) {
  return GENERIC_FAMILIES.has(font.toLowerCase()) ? font : JSON.stringify(font);
}
