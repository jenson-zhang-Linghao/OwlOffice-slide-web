import { t } from './i18n';
import { cssToHex, defaultFontPalette, hexToRgb, normalizeHex, rgbToHex, standardFontColors,
  type FontColor, type FontPalette, type Rgb } from './font-colors';

function swatch(color: string, label = color) {
  const button = document.createElement('button');
  button.type = 'button';
  button.title = label;
  button.setAttribute('aria-label', label);
  button.setAttribute('aria-pressed', 'false');
  button.style.setProperty('--swatch', color);
  return button;
}

const themeColorNames = ['浅色 1', '深色 1', '浅色 2', '深色 2', '强调色 1', '强调色 2', '强调色 3', '强调色 4', '强调色 5', '强调色 6'] as const;
const shadeNames = ['浅 80%', '浅 60%', '浅 40%', '深 25%', '深 50%'] as const;

export class FontColorTools {
  private readonly toggle: HTMLButtonElement;
  private readonly popover: HTMLElement;
  private readonly stripe: HTMLElement;
  private readonly automatic: HTMLButtonElement;
  private readonly theme: HTMLElement;
  private readonly colors = new Map<HTMLButtonElement, FontColor>();
  private palette?: FontPalette;
  private locale = '';
  private current?: FontColor;

  constructor(panel: HTMLElement, apply: (choice: FontColor) => void, refocus: () => void) {
    this.toggle = panel.querySelector('#font-color')!;
    this.popover = panel.querySelector('#font-color-palette')!;
    this.stripe = panel.querySelector('#font-color-swatch')!;
    this.automatic = this.popover.querySelector('[data-font-auto]')!;
    this.theme = this.popover.querySelector('[data-font-theme]')!;
    const standard = this.popover.querySelector('[data-font-standard]')!;
    for (const color of standardFontColors) {
      const button = swatch(color);
      this.colors.set(button, { color });
      standard.append(button);
    }
    const element = document.querySelector<HTMLDialogElement>('#font-color-dialog')!;
    const dialog = new CustomColorDialog(element, (color) => {
      if (!this.toggle.disabled) apply({ color });
    });
    element.addEventListener('close', () => { if (!element.open) refocus(); });
    this.popover.addEventListener('beforetoggle', (event) => {
      if (event.newState !== 'open') return;
      const bounds = this.toggle.getBoundingClientRect();
      const left = Math.max(6, Math.min(bounds.left, window.innerWidth - 226 - 6));
      this.popover.style.left = `${left}px`;
      this.popover.style.top = `${bounds.bottom + 3}px`;
    });
    this.popover.addEventListener('toggle', () => {
      const open = this.popover.matches(':popover-open');
      this.toggle.setAttribute('aria-expanded', String(open));
      if (!open) return;
      const bounds = this.toggle.getBoundingClientRect();
      const height = this.popover.offsetHeight;
      const top = bounds.bottom + 3 + height <= window.innerHeight - 6 ? bounds.bottom + 3
        : Math.max(6, bounds.top - height - 3);
      this.popover.style.top = `${top}px`;
      (this.popover.querySelector<HTMLButtonElement>('[aria-pressed=true]') ?? this.automatic).focus({ preventScroll: true });
    });
    this.popover.addEventListener('keydown', (event) => {
      const steps: Record<string, number> = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -10, ArrowDown: 10 };
      if (!Object.hasOwn(steps, event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      const buttons = Array.from(this.popover.querySelectorAll('button'));
      const index = buttons.indexOf(document.activeElement as HTMLButtonElement);
      const cell = index > 0 && index < buttons.length - 1;
      const step = cell ? steps[event.key] : Math.sign(steps[event.key]);
      buttons[Math.max(0, Math.min(buttons.length - 1, index + step))]?.focus();
    });
    this.popover.addEventListener('click', (event) => {
      if (!(event.target instanceof Element)) return;
      const button = event.target.closest('button');
      if (!button) return;
      this.popover.hidePopover();
      if (button.hasAttribute('data-font-custom')) {
        // Let the modal restore focus to the ribbon without moving the slide's text selection.
        this.toggle.focus({ preventScroll: true });
        dialog.open(cssToHex(this.current?.color) ?? this.palette?.automatic.color ?? '#000000');
        return;
      }
      const choice = button === this.automatic ? this.palette?.automatic : this.colors.get(button);
      if (choice) apply(choice);
    });
  }

  sync(enabled: boolean, current?: FontColor, palette = defaultFontPalette) {
    this.toggle.disabled = !enabled;
    this.current = current;
    if (!enabled && this.popover.matches(':popover-open')) this.popover.hidePopover();
    if (palette !== this.palette || this.locale !== document.documentElement.lang) {
      this.locale = document.documentElement.lang;
      this.palette = palette;
      for (const button of this.theme.querySelectorAll('button')) this.colors.delete(button);
      this.theme.replaceChildren(...palette.theme.map((choice, index) => {
        const label = [t(themeColorNames[index % 10]), index < 10 ? undefined : t(shadeNames[Math.floor(index / 10) - 1]), choice.color].filter(Boolean).join(' ');
        const button = swatch(choice.color, label);
        if (index < 10) button.classList.add('font-color-base');
        this.colors.set(button, choice);
        return button;
      }));
    }
    const hex = cssToHex(current?.color);
    this.stripe.style.backgroundColor = hex ?? (enabled ? 'transparent' : palette.automatic.color);
    const scheme = current?.colorScheme;
    const automatic = scheme?.slot === 'tx1';
    this.automatic.setAttribute('aria-pressed', String(automatic));
    const swatches = Array.from(this.colors);
    const marked = automatic ? undefined : scheme ? swatches.find(([, choice]) =>
      choice.colorScheme?.slot === scheme.slot && choice.colorScheme.shade === scheme.shade)?.[0]
      : swatches.find(([, choice]) => choice.color === hex)?.[0];
    for (const [button] of swatches) button.setAttribute('aria-pressed', String(button === marked));
  }
}

interface Hsv { hue: number; saturation: number; value: number }
const unit = (value: number) => Math.max(0, Math.min(1, value));

function toHsv([red, green, blue]: Rgb): Hsv {
  const max = Math.max(red, green, blue), min = Math.min(red, green, blue);
  const delta = max - min;
  const turn = !delta ? 0 : max === red ? (green - blue) / delta
    : max === green ? 2 + (blue - red) / delta : 4 + (red - green) / delta;
  return { hue: (turn * 60 + 360) % 360, saturation: max ? delta / max : 0, value: max / 255 };
}

function fromHsv({ hue, saturation, value }: Hsv): Rgb {
  const channel = (phase: number) => {
    const k = (phase + hue / 60) % 6;
    return 255 * value * (1 - saturation * Math.max(0, Math.min(k, 4 - k, 1)));
  };
  return [channel(5), channel(3), channel(1)];
}

class CustomColorDialog {
  private readonly hex: HTMLInputElement;
  private readonly model: HTMLSelectElement;
  private readonly channels: HTMLInputElement[];
  private readonly labels: HTMLElement[];
  private readonly sv: HTMLElement;
  private readonly hue: HTMLElement;
  private readonly originalSwatch: HTMLElement;
  private readonly nextSwatch: HTMLElement;
  private readonly tabs: HTMLButtonElement[];
  private readonly cells: HTMLButtonElement[];
  private current = '#000000';
  private hsv = toHsv([0, 0, 0]);

  constructor(private readonly root: HTMLDialogElement, apply: (hex: string) => void) {
    this.hex = root.querySelector('#font-color-hex')!;
    this.model = root.querySelector('#font-color-model')!;
    this.channels = Array.from(root.querySelectorAll('[data-color-channel]'));
    this.labels = Array.from(root.querySelectorAll('[data-channel-label]'));
    this.sv = root.querySelector('.font-dialog-sv')!;
    this.hue = root.querySelector('.font-dialog-hue')!;
    this.originalSwatch = root.querySelector('[data-current-color]')!;
    this.nextSwatch = root.querySelector('[data-new-color]')!;
    this.tabs = Array.from(root.querySelectorAll('[role=tab]'));
    const honeycomb = root.querySelector<HTMLElement>('.font-dialog-honeycomb')!;
    this.cells = this.standardCells(honeycomb);
    honeycomb.addEventListener('keydown', (event) => this.moveStandardFocus(event));
    for (const [index, tab] of this.tabs.entries()) {
      tab.addEventListener('click', () => this.showTab(index));
      tab.addEventListener('keydown', (event) => {
        if (!['ArrowLeft', 'ArrowRight'].includes(event.key)) return;
        event.preventDefault();
        this.showTab(1 - index);
        this.tabs[1 - index].focus();
      });
    }
    this.model.addEventListener('change', () => this.paint());
    this.hex.addEventListener('input', () => {
      const hex = normalizeHex(this.hex.value);
      if (!hex) return;
      this.hsv = toHsv(hexToRgb(hex));
      this.paint(this.hex);
    });
    for (const input of this.channels) input.addEventListener('input', () => this.readChannels(input));
    this.bindDrag(this.sv, (x, y) => { this.hsv.saturation = x; this.hsv.value = 1 - y; });
    this.bindDrag(this.hue, (_, y) => { this.hsv.hue = y * 360; });
    root.querySelector('[data-cancel-color]')!.addEventListener('click', () => root.close());
    root.addEventListener('click', (event) => { if (event.target === root) root.close(); });
    root.querySelector('form')!.addEventListener('submit', (event) => {
      event.preventDefault();
      const color = rgbToHex(fromHsv(this.hsv));
      root.close();
      apply(color);
    });
    root.addEventListener('keydown', (event) => event.stopPropagation());
  }

  open(color: string) {
    this.current = color;
    this.hsv = toHsv(hexToRgb(color));
    this.model.value = 'RGB';
    this.showTab(1);
    this.paint();
    this.root.showModal();
    this.hex.select();
  }

  private showTab(index: number) {
    for (const [position, tab] of this.tabs.entries()) {
      tab.setAttribute('aria-selected', String(position === index));
      tab.tabIndex = position === index ? 0 : -1;
      document.getElementById(tab.getAttribute('aria-controls')!)!.hidden = position !== index;
    }
    for (const field of [...this.channels, this.hex, this.model]) field.disabled = index !== 1;
    this.paint();
  }

  private readChannels(active: HTMLInputElement) {
    if (this.channels.some((input) => !input.validity.valid)) return;
    const values = this.channels.map((input) => input.valueAsNumber) as Rgb;
    if (this.model.value === 'HSL') {
      const [hue, s, l] = values;
      const lightness = l / 100;
      const value = lightness + s / 100 * Math.min(lightness, 1 - lightness);
      this.hsv = { hue, value, saturation: value ? 2 * (1 - lightness / value) : 0 };
    } else this.hsv = toHsv(values);
    this.paint(active);
  }

  private paint(active?: HTMLInputElement) {
    const { hue, saturation, value } = this.hsv;
    const rgb = fromHsv(this.hsv);
    const hex = rgbToHex(rgb);
    this.sv.style.setProperty('--hue', rgbToHex(fromHsv({ hue, saturation: 1, value: 1 })));
    this.sv.style.setProperty('--cursor-x', `${saturation * 100}%`);
    this.sv.style.setProperty('--cursor-y', `${(1 - value) * 100}%`);
    this.hue.style.setProperty('--cursor-y', `${hue / 360 * 100}%`);
    this.nextSwatch.style.backgroundColor = hex;
    this.originalSwatch.style.backgroundColor = this.current;
    if (active !== this.hex) this.hex.value = hex;
    const hsl = this.model.value === 'HSL';
    const names = hsl ? [t('色调'), t('饱和度'), t('亮度')] : [t('红'), t('绿'), t('蓝')];
    const lightness = value * (1 - saturation / 2);
    const chroma = lightness === 0 || lightness === 1 ? 0 : (value - lightness) / Math.min(lightness, 1 - lightness);
    const values = hsl ? [hue, chroma * 100, lightness * 100] : rgb;
    this.channels.forEach((input, index) => {
      this.labels[index].textContent = names[index];
      input.max = String(hsl ? index === 0 ? 360 : 100 : 255);
      if (active !== input) input.value = String(hsl ? Math.round(values[index] * 10) / 10 : Math.round(values[index]));
    });
    const selected = this.cells.find((button) => button.dataset.color === hex);
    const focus = this.cells.find((button) => button === document.activeElement) ?? selected ?? this.cells[0];
    for (const button of this.cells) {
      button.setAttribute('aria-pressed', String(button === selected));
      button.tabIndex = button === focus ? 0 : -1;
    }
  }

  private moveStandardFocus(event: KeyboardEvent) {
    const directions: Record<string, [number, number]> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
    const active = this.cells.find((button) => button === event.target);
    const direction = Object.hasOwn(directions, event.key) ? directions[event.key] : undefined;
    if (!active || !direction) return;
    event.preventDefault();
    const [x, y] = direction;
    let next = active;
    let distance = Infinity;
    for (const button of this.cells) {
      const dx = button.offsetLeft - active.offsetLeft, dy = button.offsetTop - active.offsetTop;
      const forward = dx * x + dy * y;
      const cost = forward + Math.abs(dx * y - dy * x) * 2;
      if (forward > 0 && cost < distance) { next = button; distance = cost; }
    }
    active.tabIndex = -1;
    next.tabIndex = 0;
    next.focus();
  }

  private bindDrag(surface: HTMLElement, update: (x: number, y: number) => void) {
    const move = (event: PointerEvent) => {
      const { left, top, width, height } = surface.getBoundingClientRect();
      update(unit((event.clientX - left) / width), unit((event.clientY - top) / height));
      this.paint();
    };
    surface.addEventListener('pointerdown', (event) => {
      if (event.button !== 0 || !event.isPrimary) return;
      event.preventDefault();
      surface.setPointerCapture(event.pointerId);
      move(event);
    });
    surface.addEventListener('pointermove', (event) => { if (surface.hasPointerCapture(event.pointerId)) move(event); });
  }

  private standardCells(grid: HTMLElement) {
    const cells: HTMLButtonElement[] = [];
    const rings = 5;
    const directions = [[1, 0], [0, 1], [-1, 1], [-1, 0], [0, -1], [1, -1]];
    const add = (q: number, r: number, color: string) => {
      const button = swatch(color);
      button.dataset.color = color;
      button.style.left = `${50 + (q + r / 2) * 8.9}%`;
      button.style.top = `${50 + r * 8.85}%`;
      button.addEventListener('click', () => { this.hsv = toHsv(hexToRgb(color)); this.paint(); });
      grid.append(button);
      cells.push(button);
    };
    add(0, 0, '#FFFFFF');
    for (let ring = 1; ring <= rings; ring++) {
      let q = 0, r = -ring;
      for (const [side, [dx, dy]] of directions.entries()) {
        for (let step = 0; step < ring; step++) {
          add(q, r, rgbToHex(fromHsv({ hue: (side + step / ring) * 60, saturation: ring / rings,
            value: 1 - Math.max(0, r / rings) * 0.72 })));
          q += dx;
          r += dy;
        }
      }
    }
    return cells;
  }
}
