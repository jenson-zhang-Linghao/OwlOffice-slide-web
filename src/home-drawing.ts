import { t } from './i18n';
import { traceShape } from './shape-path';
import { defaultFontPalette, standardFontColors, type FontPalette } from './font-colors';

export const shapeNames = {
  rect: '矩形', roundRect: '圆角矩形', ellipse: '椭圆', triangle: '三角形', diamond: '菱形', hexagon: '六边形',
  rtTriangle: '直角三角形', parallelogram: '平行四边形', trapezoid: '梯形', pentagon: '五边形',
  heptagon: '七边形', octagon: '八边形', decagon: '十边形', dodecagon: '十二边形',
  plus: '十字形', frame: '相框', donut: '圆环', noSmoking: '禁止符', heart: '心形', lightningBolt: '闪电', sun: '太阳', moon: '月亮',
  star4: '四角星', star5: '五角星', star6: '六角星', star8: '八角星', star10: '十角星', star12: '十二角星',
  star16: '十六角星', star24: '二十四角星', star32: '三十二角星', homePlate: '五边箭头',
  rightArrow: '右箭头', leftArrow: '左箭头', upArrow: '上箭头', downArrow: '下箭头',
  leftRightArrow: '左右箭头', upDownArrow: '上下箭头', chevron: '燕尾箭头',
  flowChartProcess: '过程', flowChartDecision: '判断', flowChartConnector: '连接符',
  flowChartTerminator: '开始或结束', flowChartInputOutput: '输入输出',
  flowChartPreparation: '准备', flowChartManualInput: '手动输入', flowChartPredefinedProcess: '预定义过程',
  flowChartDocument: '文档', flowChartInternalStorage: '内部存储', flowChartOffpageConnector: '跨页连接符',
  flowChartExtract: '提取', flowChartMerge: '合并', flowChartCollate: '逐份打印', flowChartSort: '排序',
} as const;

export function verticalArrow(preset: ShapePreset) {
  return preset === 'upArrow' || preset === 'downArrow' || preset === 'upDownArrow';
}

export function compactShape(preset: ShapePreset) {
  return preset === 'flowChartConnector' || /^(star\d+|pentagon|heptagon|octagon|decagon|dodecagon|plus|donut|noSmoking|heart|sun|moon)$/.test(preset);
}

export function shapePreview(preset: ShapePreset) {
  const canvas = document.createElement('canvas');
  canvas.width = 64;
  canvas.height = 48;
  canvas.setAttribute('aria-hidden', 'true');
  const ctx = canvas.getContext('2d')!;
  const height = verticalArrow(preset) ? 42 : 34;
  const width = verticalArrow(preset) ? 26 : compactShape(preset) ? height : 52;
  ctx.translate((64 - width) / 2, (48 - height) / 2);
  traceShape(ctx, { kind: 'shape', geometry: preset, frame: {
    x: 0, y: 0, width, height, rotation: 0, flipX: false, flipY: false,
  } });
  ctx.fillStyle = '#dce9f7';
  ctx.fill();
  ctx.lineWidth = 2.6;
  ctx.strokeStyle = '#2b579a';
  ctx.stroke();
  return canvas;
}
export type ShapePreset = keyof typeof shapeNames;
export interface ShapePaint { fill?: string | null; outline?: string | null }

interface DrawingActions {
  insert: (preset: ShapePreset) => void;
  style: (paint: ShapePaint) => void;
}

const styles = [
  { name: t('海军蓝'), fill: '#2B579A', outline: '#21477F' },
  { name: t('雾蓝'), fill: '#DCE9F7', outline: '#638DBB' },
  { name: t('浅青'), fill: '#DCF1ED', outline: '#43877C' },
  { name: t('暖砂'), fill: '#FAE8D9', outline: '#B77F56' },
  { name: t('浅紫'), fill: '#EAE4F6', outline: '#8273AA' },
  { name: t('仅轮廓'), fill: null, outline: '#344C68' },
] as const;

export function bindRibbonPopover(trigger: HTMLButtonElement, popover: HTMLElement) {
  const triggers = document.querySelectorAll<HTMLButtonElement>(`button[popovertarget="${popover.id}"]`);
  const place = () => {
    const visible = trigger.getClientRects().length ? trigger : Array.from(triggers).find(button => button.getClientRects().length) ?? trigger;
    const bounds = visible.getBoundingClientRect();
    const { width, height } = popover.getBoundingClientRect();
    const below = bounds.bottom + 4;
    popover.style.left = `${Math.max(6, Math.min(bounds.left, window.innerWidth - width - 6))}px`;
    popover.style.top = `${Math.max(6, Math.min(below, window.innerHeight - height - 6))}px`;
  };
  const buttons = () => Array.from(popover.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
  popover.addEventListener('toggle', () => {
    const open = popover.matches(':popover-open');
    for (const button of triggers) button.setAttribute('aria-expanded', String(open && button === trigger));
    if (!open) return;
    place();
    const input = popover.querySelector('input');
    if (input) {
      input.focus({ preventScroll: true });
      input.select();
    } else (popover.querySelector<HTMLButtonElement>('button[aria-pressed="true"]') ?? buttons()[0])?.focus({ preventScroll: true });
  });
  popover.addEventListener('keydown', (event) => {
    event.stopPropagation();
    if (event.target instanceof HTMLInputElement) return;
    if (!['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
    event.preventDefault();
    const choices = buttons();
    if (!choices.length) return;
    const current = choices.indexOf(document.activeElement as HTMLButtonElement);
    const vertical = event.key === 'ArrowUp' || event.key === 'ArrowDown';
    const step = vertical && popover.classList.contains('shape-gallery')
      ? getComputedStyle(popover).gridTemplateColumns.split(' ').length : 1;
    const offset = ['ArrowLeft', 'ArrowUp'].includes(event.key) ? -step : step;
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? choices.length - 1 : (current + offset + choices.length) % choices.length;
    choices[next]?.focus();
  });
  window.addEventListener('resize', () => { if (popover.matches(':popover-open')) place(); });
  for (const button of triggers) {
    button.addEventListener('click', () => { trigger = button; });
    button.closest('.ribbon-panel')?.addEventListener('scroll', () => {
      if (popover.matches(':popover-open')) popover.hidePopover();
    }, { passive: true });
  }
}

function button(label: string) {
  const control = document.createElement('button');
  control.type = 'button';
  control.textContent = label;
  return control;
}

export class HomeDrawingTools {
  private readonly insert: HTMLButtonElement;
  private readonly styleTriggers: HTMLButtonElement[];
  private readonly colors: { menu: HTMLElement; property: keyof ShapePaint }[];
  private palette?: FontPalette;
  private locale = '';

  constructor(private readonly actions: DrawingActions) {
    const connect = (id: string, menuId: string) => {
      const trigger = document.getElementById(id) as HTMLButtonElement;
      const menu = document.getElementById(menuId)!;
      bindRibbonPopover(trigger, menu);
      return { trigger, menu };
    };
    const gallery = connect('home-insert-shape', 'shape-gallery');
    this.insert = gallery.trigger;
    for (const preset of Object.keys(shapeNames) as ShapePreset[]) {
      const choice = button(shapeNames[preset]);
      choice.dataset.insertShape = preset;
      choice.prepend(shapePreview(preset));
      choice.addEventListener('click', () => {
        gallery.menu.hidePopover();
        actions.insert(preset);
      });
      gallery.menu.append(choice);
    }
    const quick = connect('shape-styles-toggle', 'shape-style-menu');
    for (const { name, fill, outline } of styles) {
      const choice = button(name);
      const sample = document.createElement('span');
      sample.className = 'shape-style-sample';
      sample.setAttribute('aria-hidden', 'true');
      sample.style.setProperty('--sample-fill', fill ?? 'transparent');
      sample.style.setProperty('--sample-outline', outline);
      choice.prepend(sample);
      choice.addEventListener('click', () => { quick.menu.hidePopover(); actions.style({ fill, outline }); });
      quick.menu.append(choice);
    }
    const fill = connect('shape-fill-toggle', 'shape-fill-menu');
    const outline = connect('shape-outline-toggle', 'shape-outline-menu');
    this.styleTriggers = [quick.trigger, fill.trigger, outline.trigger];
    this.colors = [{ menu: fill.menu, property: 'fill' }, { menu: outline.menu, property: 'outline' }];
  }

  sync(editable: boolean, selected: boolean, palette = defaultFontPalette) {
    this.insert.disabled = !editable;
    for (const trigger of this.styleTriggers) trigger.disabled = !selected;
    for (const trigger of [this.insert, ...this.styleTriggers]) {
      const menu = document.getElementById(trigger.getAttribute('aria-controls')!);
      if (trigger.disabled && menu?.matches(':popover-open')) menu.hidePopover();
    }
    if (palette === this.palette && this.locale === document.documentElement.lang) return;
    this.locale = document.documentElement.lang;
    this.palette = palette;
    const colorChoices = new Set([...palette.theme.slice(0, 10).map(({ color }) => color), ...standardFontColors]);
    for (const { menu, property } of this.colors) {
      const clear = button(property === 'fill' ? t('无填充') : t('无轮廓'));
      clear.className = 'shape-paint-clear';
      const pick = (value: string | null) => { menu.hidePopover(); this.actions.style({ [property]: value }); };
      clear.addEventListener('click', () => pick(null));
      const grid = document.createElement('div');
      grid.className = 'shape-paint-grid';
      for (const color of colorChoices) {
        const choice = button('');
        choice.title = color;
        choice.setAttribute('aria-label', color);
        choice.style.setProperty('--paint', color);
        choice.addEventListener('click', () => pick(color));
        grid.append(choice);
      }
      menu.replaceChildren(clear, grid);
    }
  }
}
