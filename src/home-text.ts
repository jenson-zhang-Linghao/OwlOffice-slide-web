import { t } from './i18n';
import { bindRibbonPopover } from './home-drawing';
import { canIndent } from './lists';
import type { TextFormat } from './edit-text';
import { FontColorTools } from './font-color-tools';
import { cssToHex, type FontPalette } from './font-colors';
import { CHINESE_FONTS, fontPointSizes, fontStack, LATIN_FONTS } from './fonts';
import { ParagraphTools } from './paragraph-tools';
import type { Paragraph, TextBody, TextStyle } from './model';

export interface TextSelectionStyles {
  runs: TextStyle[];
  paragraphs: Paragraph[];
  boxes: { body: TextBody; width: number }[];
}
export type TextFormatting = Omit<TextFormat, 'start' | 'end'>;
type CharacterToggle = 'bold' | 'italic' | 'underline' | 'strike';
type ClipboardCommand = 'cut' | 'copy' | 'paste';
type ClipboardState = Readonly<Record<ClipboardCommand, boolean>>;

interface HomeTextActions {
  format: (style: TextFormatting) => void;
  clipboard: (action: ClipboardCommand) => void;
  refocus: () => void;
}

function common<T, V>(items: T[], get: (item: T) => V) {
  const value = items.length ? get(items[0]) : undefined;
  return items.every((item) => get(item) === value) ? value : undefined;
}

const toPoints = (pixels: number) => Math.round(pixels * 75) / 100;
const listedFonts = new Set<string>([...CHINESE_FONTS, ...LATIN_FONTS]);

function fontOption(name: string) {
  const option = new Option(name, name);
  option.style.fontFamily = fontStack(name);
  return option;
}

function nextPointSize(pixels: number | undefined, grow: boolean) {
  if (pixels === undefined) return;
  const points = toPoints(pixels);
  return grow ? fontPointSizes.find((size) => size > points) : fontPointSizes.filter((size) => size < points).at(-1);
}

export class HomeTextTools {
  private readonly family: HTMLSelectElement;
  private readonly size: HTMLSelectElement;
  private readonly documentFonts: HTMLOptGroupElement;
  private readonly documentFontNames = new Set<string>();
  private readonly color: FontColorTools;
  private readonly highlight: HTMLButtonElement;
  private readonly highlightMenu: HTMLElement;
  private readonly highlightSwatch: HTMLElement;
  private readonly clear: HTMLButtonElement;
  private readonly paragraphTools: ParagraphTools;
  private readonly spacing: HTMLSelectElement;
  private readonly toggles: HTMLButtonElement[];
  private readonly lists: HTMLButtonElement[];
  private readonly indents: HTMLButtonElement[];
  private readonly alignment: HTMLButtonElement[];
  private readonly baseline: HTMLButtonElement[];
  private readonly sizeSteps: HTMLButtonElement[];
  private readonly clipboard: ReadonlyMap<ClipboardCommand, HTMLButtonElement>;
  private styles?: TextSelectionStyles;

  constructor(panel: HTMLElement, actions: HomeTextActions) {
    this.family = panel.querySelector('#font-family')!;
    this.size = panel.querySelector('#font-size')!;
    for (const [label, names] of [[t('中文字体'), CHINESE_FONTS], [t('西文字体'), LATIN_FONTS]] as const) {
      const group = document.createElement('optgroup');
      group.label = label;
      group.append(...names.map(fontOption));
      this.family.append(group);
    }
    this.documentFonts = document.createElement('optgroup');
    this.documentFonts.label = t('文档字体');
    this.size.append(...fontPointSizes.map((points) => new Option(String(points), String(points))));
    this.color = new FontColorTools(panel, ({ color, colorScheme }) => actions.format({ run: { color, colorScheme } }), actions.refocus);
    this.highlight = panel.querySelector('#highlight')!;
    this.highlightMenu = panel.querySelector('#highlight-menu')!;
    this.highlightSwatch = panel.querySelector('#highlight-swatch')!;
    bindRibbonPopover(this.highlight, this.highlightMenu);
    const highlight = (color: string | null) => {
      this.highlightMenu.hidePopover();
      actions.format({ run: { highlight: color } });
    };
    const colors = { 黄色: '#FFFF00', 亮绿: '#00FF00', 青色: '#00FFFF', 粉色: '#FF69B4', 橙色: '#FFB347',
      浅蓝: '#99CCFF', 浅紫: '#CC99FF', 灰色: '#C0C0C0' };
    const grid = this.highlightMenu.querySelector('.shape-paint-grid')!;
    for (const [name, color] of Object.entries(colors)) {
      const choice = document.createElement('button');
      choice.type = 'button';
      choice.title = name;
      choice.setAttribute('aria-label', name);
      choice.style.setProperty('--paint', color);
      choice.addEventListener('click', () => highlight(color));
      grid.append(choice);
    }
    this.highlightMenu.querySelector('.shape-paint-clear')!.addEventListener('click', () => highlight(null));
    this.clear = panel.querySelector('#clear-format')!;
    this.clear.addEventListener('click', () => actions.format({ run: { reset: true } }));
    this.paragraphTools = new ParagraphTools(panel, actions.format);
    this.spacing = panel.querySelector('#line-spacing')!;
    this.toggles = Array.from(panel.querySelectorAll('button[data-font-toggle]'));
    this.lists = Array.from(panel.querySelectorAll('button[data-list]'));
    this.indents = Array.from(panel.querySelectorAll('button[data-indent]'));
    for (const button of this.lists) {
      button.addEventListener('click', () => {
        const kind = button.dataset.list;
        const remove = this.styles?.paragraphs.every(p => p.list?.kind === kind);
        actions.format({ paragraph: { list: remove ? null : kind === 'bullet'
          ? { kind: 'bullet', char: '•' } : { kind: 'number', type: 'arabicPeriod' } } });
      });
    }
    for (const button of this.indents) {
      button.addEventListener('click', () => actions.format({ paragraph: { indentStep: button.dataset.indent === '1' ? 1 : -1 } }));
    }
    this.alignment = Array.from(panel.querySelectorAll('button[data-align]'));
    this.baseline = Array.from(panel.querySelectorAll('button[data-baseline]'));
    this.sizeSteps = Array.from(panel.querySelectorAll('button[data-size-step]'));
    const clipboard = ['paste', 'cut', 'copy'] as const;
    this.clipboard = new Map(clipboard.map((action) => {
      const button = panel.querySelector<HTMLButtonElement>(`#${action}-text`)!;
      button.addEventListener('click', () => actions.clipboard(action));
      return [action, button];
    }));
    panel.addEventListener('mousedown', (event) => {
      if (event.button === 0 && event.target instanceof Element && event.target.closest('[data-text-tools] button')) event.preventDefault();
    });
    this.family.addEventListener('change', () => {
      const font = this.family.value;
      if (font) actions.format({ run: { font, eastAsianFont: font } });
    });
    this.size.addEventListener('change', () => {
      if (this.size.value) actions.format({ run: { size: Number(this.size.value) / 0.75 } });
    });
    this.spacing.addEventListener('change', () => {
      if (this.spacing.value) actions.format({ paragraph: { lineSpacing: { value: Number(this.spacing.value), relative: true } } });
    });
    for (const button of this.toggles) {
      const property = button.dataset.fontToggle as CharacterToggle;
      button.addEventListener('click', () => actions.format({ run: { [property]: !this.styles?.runs.every((style) => style[property]) } }));
    }
    for (const button of this.alignment) {
      button.addEventListener('click', () => actions.format({ paragraph: { align: button.dataset.align as Paragraph['align'] } }));
    }
    for (const button of this.baseline) {
      const baseline = Number(button.dataset.baseline);
      button.addEventListener('click', () => actions.format({ run: { baseline: this.styles?.runs.every((style) => style.baseline === baseline) ? 0 : baseline } }));
    }
    for (const button of this.sizeSteps) {
      button.addEventListener('click', () => {
        const points = nextPointSize(this.styles?.runs[0]?.size, button.dataset.sizeStep === '1');
        if (points !== undefined) actions.format({ run: { size: points / 0.75 } });
      });
    }
  }

  resetDocumentFonts() {
    this.documentFonts.remove();
    this.documentFonts.replaceChildren();
    this.documentFontNames.clear();
  }

  sync(styles: TextSelectionStyles | undefined, clipboard: ClipboardState, palette?: FontPalette) {
    this.styles = styles;
    const runs = styles?.runs ?? [];
    const paragraphs = styles?.paragraphs ?? [];
    this.paragraphTools.sync(paragraphs, styles?.boxes ?? []);
    for (const control of [this.clear, this.family, this.size, ...this.toggles, ...this.baseline]) control.disabled = !runs.length;
    for (const button of this.sizeSteps) button.disabled = nextPointSize(runs[0]?.size, button.dataset.sizeStep === '1') === undefined;
    for (const button of this.lists) {
      const active = common(paragraphs, p => p.list?.kind === button.dataset.list);
      button.setAttribute('aria-pressed', active === undefined && paragraphs.length ? 'mixed' : String(Boolean(active)));
    }
    for (const button of this.indents) button.disabled = !paragraphs.some(p => canIndent(p, Number(button.dataset.indent)));
    for (const control of [this.spacing, ...this.alignment, ...this.lists]) control.disabled = !paragraphs.length;
    for (const [action, button] of this.clipboard) button.disabled = !clipboard[action];
    const family = common(runs, (style) => style.font) ?? '';
    for (const { font } of runs) {
      if (!font || listedFonts.has(font) || this.documentFontNames.has(font)) continue;
      if (!this.documentFonts.isConnected) this.family.append(this.documentFonts);
      this.documentFonts.append(fontOption(font));
      this.documentFontNames.add(font);
    }
    this.family.value = family;
    const points = common(runs, (style) => toPoints(style.size));
    const value = points === undefined ? '' : String(points);
    const extra = this.size.querySelector<HTMLOptionElement>('option[data-document-size]');
    if (extra && extra.value !== value) extra.remove();
    if (value && !Array.from(this.size.options).some((option) => option.value === value)) {
      const option = new Option(value, value);
      option.setAttribute('data-document-size', '');
      const next = Array.from(this.size.options).find((item) => Number(item.value) > Number(value));
      this.size.insertBefore(option, next ?? null);
    }
    this.size.value = value;
    const color = common(runs, (style) => cssToHex(style.color));
    const scheme = common(runs, ({ colorScheme }) => colorScheme && `${colorScheme.slot}:${colorScheme.shade ?? 0}`);
    this.highlight.disabled = !runs.length;
    if (!runs.length && this.highlightMenu.matches(':popover-open')) this.highlightMenu.hidePopover();
    this.highlightSwatch.style.backgroundColor = common(runs, style => style.highlight) ?? 'transparent';
    this.color.sync(Boolean(runs.length), color ? { color, colorScheme: scheme ? runs[0].colorScheme : undefined } : undefined, palette);
    this.spacing.value = String(common(paragraphs, (paragraph) => paragraph.lineSpacing?.relative ? paragraph.lineSpacing.value : '') ?? '');
    for (const button of this.toggles) {
      const value = common(runs, (style) => style[button.dataset.fontToggle as CharacterToggle]);
      button.setAttribute('aria-pressed', value === undefined && runs.length ? 'mixed' : String(Boolean(value)));
    }
    const baseline = common(runs, (style) => style.baseline ?? 0);
    for (const button of this.baseline) button.setAttribute('aria-pressed', String(Number(button.dataset.baseline) === baseline));
    const alignment = common(paragraphs, (paragraph) => paragraph.align);
    for (const button of this.alignment) button.setAttribute('aria-pressed', String(button.dataset.align === alignment));
  }
}
