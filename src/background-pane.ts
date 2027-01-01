import { onLanguageChange, t } from './i18n';
import { cssToHex, defaultFontPalette } from './font-colors';
import { canvasPicture, defaultTile, solidColor, textureTile, transparency } from './background-fill';
import { paintFill, patternPresets } from './paint-fill';
import { backgroundPlacement, type BackgroundFit } from './slide-design';
import type { EditableSlide, SlideBackground } from './edit-session';
import type { Fill, Presentation } from './model';
import './background-pane.css';

const get = (id: string) => document.getElementById(id)!;
const input = (id: string) => get(id) as HTMLInputElement;
const button = (id: string) => get(id) as HTMLButtonElement;
const themes = ['浅色 1', '深色 1', '浅色 2', '深色 2', '强调色 1', '强调色 2', '强调色 3', '强调色 4', '强调色 5', '强调色 6'] as const;
type Pattern = Extract<Fill, { kind: 'pattern' }>;

export class BackgroundPane {
  private panel = get('background-pane');
  private trigger = button('format-background');
  private modes = Array.from(this.panel.querySelectorAll<HTMLInputElement>('[name=bg-type]'));
  private fit = get('background-fit') as HTMLSelectElement;
  private slide?: EditableSlide;
  private deck?: Presentation;
  private legacy = false;
  private preset = 'diagCross';
  private tiles = new Map<string, HTMLButtonElement>();
  private swatches: HTMLButtonElement[][] = [];
  private lastColors = '';
  preview?: Fill;

  constructor(private apply: (fill: SlideBackground, all: boolean) => void,
    private repaint: () => void, private upload: (picture: Promise<Extract<Fill, { kind: 'image' }>>) => void) {
    button('close-background').onclick = () => this.close();
    this.panel.onkeydown = e => {
      if (e.key === 'Escape') {
        e.preventDefault();
        this.close();
        get('slide').focus({ preventScroll: true });
      }
      if (!e.metaKey && !e.ctrlKey) e.stopPropagation();
    };
    for (const radio of this.modes) radio.onchange = () => {
      this.mode(radio.value);
      if (radio.value === 'image') button('apply-background').disabled = true;
      if (radio.value !== 'image') this.commit(this.value(radio.value));
    };
    for (const id of ['quick-background', 'background-colors']) {
      this.swatches.push(themes.map((_, index) => {
        const swatch = document.createElement('button');
        swatch.type = 'button';
        swatch.onclick = () => {
          const color = (this.slide?.fontPalette ?? defaultFontPalette).theme[index];
          if (id === 'background-colors' && input('solid-alpha').valueAsNumber) {
            input('background-color').value = color.color;
            this.commit(this.value('solid'));
          } else this.commit(color);
        };
        get(id).append(swatch);
        return swatch;
      }));
    }

    for (const field of this.panel.querySelectorAll<HTMLInputElement>('section input')) {
      const kind = field.closest<HTMLElement>('[data-fill]')!.dataset.fill!;
      field.oninput = () => {
        this.updateSamples();
        if (!field.validity.valid) return;
        const next = this.value(kind);
        this.preview = 'kind' in next ? next : { kind: 'solid', color: next.color };
        this.repaint();
      };
      field.onchange = () => {
        if (field.validity.valid) this.commit(this.value(kind));
        else { this.preview = undefined; this.readValues(); this.repaint(); }
      };
    }
    this.fit.onchange = () => {
      const fill = this.slide?.background;
      if (fill?.kind !== 'image' || !this.deck) return;
      const tile = this.fit.value === 'tile';
      this.commit({ ...fill, tile: tile ? defaultTile : undefined,
        ...backgroundPlacement(this.deck, fill.image, tile ? 'stretch' : this.fit.value as BackgroundFit) });
    };
    const gradients = [['晨雾', '#ffffff', '#c7e1fa'], ['薄荷', '#f5fcfb', '#84d4bd'],
      ['晚霞', '#ffe6b8', '#f69891'], ['深海', '#102146', '#2864b2'], ['星夜', '#29285e', '#9465c8']] as const;
    for (const [name, start, end] of gradients) {
      const chip = document.createElement('button');
      chip.style.background = 'linear-gradient(135deg,' + start + ',' + end + ')';
      onLanguageChange(() => { chip.title = t(name); chip.setAttribute('aria-label', chip.title); });
      chip.onclick = () => {
        input('gradient-from').value = start;
        input('gradient-to').value = end;
        input('gradient-angle').value = '45';
        this.commit(this.value('linear'));
      };
      get('gradient-presets').append(chip);
    }
    for (const preset of patternPresets) {
      const chip = document.createElement('button');
      const tile = document.createElement('canvas');
      tile.width = 40; tile.height = 26;
      chip.append(tile);
      const number = this.tiles.size + 1;
      onLanguageChange(() => { chip.title = t('图案 {0}', number); chip.setAttribute('aria-label', chip.title); });
      chip.onclick = () => { this.preset = preset; this.commit(this.pattern(preset)); };
      this.tiles.set(preset, chip);
      get('bg-patterns').append(chip);
    }
    (['细麻布', '羊皮纸', '浅色木纹'] as const).forEach((name, i) => {
      const tile = textureTile(i);
      const chip = document.createElement('button');
      chip.append(tile);
      onLanguageChange(() => { chip.title = t(name); chip.setAttribute('aria-label', chip.title); });
      chip.onclick = () => this.upload(canvasPicture(tile).then(image => ({ ...image, tile: defaultTile })));
      get('bg-textures').append(chip);
    });
    button('restore-background').onclick = () => this.commit(null);
    button('apply-background').onclick = () => {
      const fill = this.slide?.background;
      if (!fill || fill.kind === 'path') return;
      this.apply(fill.kind === 'solid' ? this.slide?.backgroundOverride ?? { color: fill.color } : fill, true);
    };
  }

  get open() { return !this.panel.hidden; }

  show() {
    this.panel.hidden = false;
    this.trigger.setAttribute('aria-expanded', 'true');
    this.readValues();
  }

  close() {
    this.panel.hidden = true;
    this.trigger.setAttribute('aria-expanded', 'false');
    if (this.preview) { this.preview = undefined; this.repaint(); }
  }

  private mode(kind: string) {
    for (const radio of this.modes) radio.checked = radio.value === kind;
    for (const section of this.panel.querySelectorAll<HTMLElement>('[data-fill]')) section.hidden = section.dataset.fill !== kind;
  }

  private commit(fill: SlideBackground) {
    this.preview = undefined;
    this.apply(fill, false);
  }

  private pattern(preset: string): Pattern {
    return { kind: 'pattern', preset, foreground: input('bg-fg').value, background: input('bg-back').value };
  }

  private value(kind: string): NonNullable<SlideBackground> {
    if (kind === 'pattern') return this.pattern(this.preset);
    if (kind === 'linear') return { kind: 'linear', angle: input('gradient-angle').valueAsNumber * Math.PI / 180,
      scaled: false, stops: [{ offset: 0, color: input('gradient-from').value }, { offset: 1, color: input('gradient-to').value }] };
    const fill = this.slide?.background;
    if (kind === 'image' && fill?.kind === 'image') return { ...fill, opacity: 1 - input('background-transparency').valueAsNumber / 100 };
    return { color: solidColor(input('background-color').value, input('solid-alpha').valueAsNumber) };
  }

  private updateSamples() {
    get('solid-percent').textContent = input('solid-alpha').value + '%';
    get('background-percent').textContent = input('background-transparency').value + '%';
    get('gradient-preview').style.background = 'linear-gradient(' + (90 + input('gradient-angle').valueAsNumber)
      + 'deg,' + input('gradient-from').value + ',' + input('gradient-to').value + ')';
    const colors = input('bg-fg').value + input('bg-back').value;
    for (const [preset, chip] of this.tiles) {
      chip.setAttribute('aria-pressed', String(this.preset === preset));
      if (colors === this.lastColors) continue;
      const tile = chip.firstElementChild as HTMLCanvasElement;
      const ctx = tile.getContext('2d')!;
      ctx.beginPath();
      ctx.rect(0, 0, tile.width, tile.height);
      paintFill(ctx, this.pattern(preset), tile.width, tile.height);
    }
    this.lastColors = colors;
  }

  private readValues() {
    const fill = this.slide?.background;
    this.mode(fill?.kind === 'path' ? 'linear' : fill?.kind ?? 'solid');
    const solid = fill?.kind === 'solid' ? fill.color : '#FFFFFF';
    input('background-color').value = cssToHex(solid) ?? '#ffffff';
    input('solid-alpha').value = String(transparency(solid));
    const gradient = fill?.kind === 'linear' ? fill : undefined;
    input('gradient-from').value = cssToHex(gradient?.stops[0]?.color) ?? '#ffffff';
    input('gradient-to').value = cssToHex(gradient?.stops.at(-1)?.color) ?? '#c7e1fa';
    input('gradient-angle').value = String(gradient ? (360 + Math.round(gradient.angle * 18000 / Math.PI) / 100) % 360 : 45);
    if (fill?.kind === 'pattern') {
      this.preset = fill.preset;
      input('bg-fg').value = cssToHex(fill.foreground) ?? '#000000';
      input('bg-back').value = cssToHex(fill.background) ?? '#ffffff';
    }
    const unsupported = fill?.kind === 'image' && !this.legacy && !fill.mediaPart && !fill.embedded;
    get('bg-unsupported').hidden = !unsupported;
    get('picture-bg-options').hidden = fill?.kind !== 'image' || unsupported;
    if (fill?.kind === 'image' && this.deck) {
      const deck = this.deck;
      const fit = (['cover', 'contain', 'stretch'] as const).find(mode => {
        const { crop, inset } = backgroundPlacement(deck, fill.image, mode);
        return crop.every((v, i) => Math.abs(v - fill.crop[i]) < .00001 && Math.abs(inset[i] - fill.inset[i]) < .00001);
      });
      this.fit.value = fill.tile ? 'tile' : fit ?? 'custom';
      input('background-transparency').value = String(Math.round((1 - (fill.opacity ?? 1)) * 100));
    }
    this.updateSamples();
  }

  sync(deck: Presentation | undefined, slide: EditableSlide | undefined, selected: EditableSlide[], page: number, legacy: boolean) {
    this.deck = deck;
    this.legacy = legacy;
    this.panel.inert = !slide;
    const changed = this.slide !== slide;
    this.slide = slide;
    const fill = slide?.background;
    const solid = fill?.kind === 'solid' ? cssToHex(fill.color) : undefined;
    this.trigger.disabled = button('quick-picture').disabled = button('picture-bg').disabled = !slide;
    for (const group of this.swatches) group.forEach((chip, i) => {
      const color = (slide?.fontPalette ?? defaultFontPalette).theme[i].color;
      chip.disabled = !slide;
      chip.title = t(themes[i]) + ' · ' + color;
      chip.setAttribute('aria-label', chip.title);
      chip.style.background = color;
      chip.setAttribute('aria-pressed', String(color === solid));
    });
    if (changed) this.preview = undefined;
    if (!slide || !this.open) return;
    if (changed) this.readValues();
    const master = slide.design?.kind;
    get('bg-scope').textContent = master ? (master === 'layout' ? t('版式') : t('母版')) + ' · ' + slide.name :
      selected.length > 1 ? t('已选 {0} 张幻灯片', selected.length) : t('当前幻灯片 · 第 {0} 页', page + 1);
    const hide = input('hide-master');
    hide.closest<HTMLElement>('.ribbon-options')!.hidden = master === 'master';
    hide.checked = Boolean(slide.hideMaster);
    hide.indeterminate = selected.some(item => !!item.hideMaster !== hide.checked);
    get('bg-legacy').hidden = !legacy;
    get('reset-background-label').textContent = !master ? t('重置背景') : master === 'layout' ? t('继承母版背景') : t('还原母版背景');
    button('restore-background').disabled = master === 'master' ? slide.backgroundOverride === undefined : !selected.some(item => item.customBackground);
    button('apply-background').hidden = !!master;
    button('apply-background').disabled = !deck || deck.slides.length < 2 || !fill || fill.kind === 'path' ||
      (fill.kind === 'image' && !legacy && !fill.mediaPart && !fill.embedded) ||
      (this.modes.some(mode => mode.checked && mode.value === 'image') && fill.kind !== 'image');
  }
}
