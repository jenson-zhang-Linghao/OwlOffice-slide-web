import { t } from './i18n';
import { attr, child, children } from './ooxml';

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

const slots = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];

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
