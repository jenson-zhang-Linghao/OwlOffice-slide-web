import { onLanguageChange, t } from './i18n';
import { cssToHex, defaultFontPalette } from './font-colors';
import { bindRibbonPopover } from './home-drawing';
import { themePresets, type ThemePreset } from './themes';
import type { EditableSlide, SlideBackground } from './edit-session';
import type { Presentation } from './model';
import type { SlideLayout } from './pptx';
import { paintSlide } from './render';
import { backgroundPlacement, layoutName, type BackgroundFit } from './slide-design';

interface Actions {
  repaint: () => void;
  layout: (layout: SlideLayout, insert: boolean) => void;
  theme: (preset: ThemePreset) => void;
  background: (color: SlideBackground, all: boolean) => void;
}

const button = (id: string) => document.getElementById(id) as HTMLButtonElement;
const themeLabels = ['浅色 1', '深色 1', '浅色 2', '深色 2', '强调色 1', '强调色 2', '强调色 3', '强调色 4', '强调色 5', '强调色 6'] as const;

export class DesignTools {
  private readonly gallery = document.getElementById('layout-gallery')!;
  private readonly options = document.getElementById('layout-options')!;
  private readonly triggers = ['add-layout', 'change-layout', 'design-layout'].map(button);
  private readonly colors = document.getElementById('background-colors')!;
  private readonly custom = document.getElementById('background-color') as HTMLInputElement;
  private readonly fit = document.getElementById('background-fit') as HTMLSelectElement;
  private readonly transparency = document.getElementById('background-transparency') as HTMLInputElement;
  private readonly percent = document.getElementById('background-percent') as HTMLOutputElement;
  private readonly swatches: HTMLButtonElement[] = [];
  private layouts: SlideLayout[] = [];
  private current?: SlideLayout;
  private slide?: EditableSlide;
  private deck?: Presentation;
  private insert = false;
  private master = false;
  private readonly follow = document.getElementById('follow-master') as HTMLInputElement;

  get followMaster() { return this.master && this.follow.checked; }

  setMasterMode(scope?: { total: number; overridden: number }) {
    this.master = !!scope;
    this.follow.checked = false;
    document.getElementById('master-controls')!.hidden = !scope;
    document.getElementById('master-scope')!.hidden = !scope;
    document.getElementById('reset-background-label')!.textContent = scope ? t('还原母版背景') : t('恢复版式背景');
    for (const trigger of document.querySelectorAll<HTMLButtonElement>('[data-edit-master]')) {
      trigger.toggleAttribute('data-close', !!scope);
      trigger.title = scope ? t('应用更改并返回普通视图（Esc）') : t('编辑当前母版的公共图形与背景');
      trigger.querySelector('.master-action')!.textContent = scope ? t('关闭母版视图') : t('幻灯片母版');
    }
    if (!scope) return;
    const { total, overridden } = scope;
    document.getElementById('master-summary')!.textContent = t("关联 {0} 页 · {1} 页有独立背景", total, overridden);
    this.follow.disabled = !overridden;
    const update = () => {
      const count = total - (this.follow.checked ? 0 : overridden);
      document.getElementById('master-hint')!.textContent = count
        ? t("应用后，{0} 页跟随母版背景", count) : t('目前 0 页跟随，勾选上方选项统一背景');
    };
    this.follow.onchange = update;
    update();
  }

  constructor(private readonly actions: Actions) {
    this.bindGradient();
    this.fit.onchange = () => {
      const fill = this.picture;
      if (!fill || !this.deck) return;
      actions.background({ ...fill, ...backgroundPlacement(this.deck, fill.image, this.fit.value as BackgroundFit) }, false);
    };
    this.transparency.oninput = () => {
      this.percent.value = this.transparency.value + '%';
      actions.repaint();
    };
    this.transparency.onchange = () => {
      const preview = this.picturePreview;
      if (preview) actions.background(preview, false);
    };
    for (const preset of themePresets) {
      const card = document.createElement('button');
      card.type = 'button';
      onLanguageChange(() => { card.title = t('应用到整篇 · ') + [preset.name, preset.title, preset.body, preset.chinese].join(' / '); });
      const ribbon = document.createElement('span');
      for (const color of preset.colors.slice(4, 10)) {
        const chip = document.createElement('i');
        chip.style.background = '#' + color;
        ribbon.append(chip);
      }
      const sample = document.createElement('b');
      sample.textContent = 'Aa';
      sample.style.fontFamily = preset.title;
      sample.style.color = '#' + preset.colors[2];
      card.append(sample, ribbon, preset.name);
      card.addEventListener('click', () => actions.theme(preset));
      document.getElementById('theme-options')!.append(card);
    }
    bindRibbonPopover(this.triggers[0], this.gallery);
    for (const trigger of this.triggers) {
      trigger.addEventListener('click', () => { this.insert = trigger.id === 'add-layout'; });
    }
    this.gallery.addEventListener('beforetoggle', event => {
      if (event.newState === 'open') this.populate();
    });
    button('reset-layout').addEventListener('click', () => {
      if (this.current) actions.layout(this.current, false);
    });
    for (const [index, name] of themeLabels.entries()) {
      const swatch = document.createElement('button');
      swatch.type = 'button';
      swatch.setAttribute('aria-label', name);
      swatch.addEventListener('click', () => actions.background(this.palette.theme[index], false));
      this.swatches.push(swatch);
      this.colors.append(swatch);
    }
    this.custom.addEventListener('change', () => actions.background({ color: this.custom.value.toUpperCase() }, false));
    button('restore-background').addEventListener('click', () => actions.background(null, false));
    button('apply-background').addEventListener('click', () => {
      const color = this.solid;
      if (this.picture) actions.background(this.picture, true);
      else if (this.slide?.background?.kind === 'linear') actions.background(this.slide.background, true);
      else if (color) actions.background(this.slide?.backgroundOverride ?? { color }, true);
    });
  }

  private bindGradient() {
    const form = document.querySelector<HTMLFormElement>('#gradient-editor')!;
    bindRibbonPopover(button('gradient-bg'), form);
    const from = form.querySelector<HTMLInputElement>('#gradient-from')!;
    const to = form.querySelector<HTMLInputElement>('#gradient-to')!;
    const angle = form.querySelector<HTMLInputElement>('#gradient-angle')!;
    const preview = () => {
      form.querySelector<HTMLElement>('#gradient-preview')!.style.background =
        'linear-gradient(' + (90 + angle.valueAsNumber) + 'deg,' + from.value + ',' + to.value + ')';
    };
    const set = (start: string, end: string, degrees: number) => {
      from.value = start;
      to.value = end;
      angle.value = String(degrees);
      preview();
    };
    const presets = [[t('晨雾'), '#FFFFFF', '#C7E1FA'], [t('薄荷'), '#F5FCFB', '#84D4BD'],
      [t('晚霞'), '#FFE6B8', '#F69891'], [t('深海'), '#102146', '#2864B2'], [t('星夜'), '#29285E', '#9465C8']];
    for (const [name, start, end] of presets) {
      const chip = document.createElement('button');
      chip.type = 'button';
      chip.title = name;
      chip.setAttribute('aria-label', name);
      chip.style.background = 'linear-gradient(135deg,' + start + ',' + end + ')';
      chip.addEventListener('click', () => set(start, end, 45));
      form.querySelector('#gradient-presets')!.append(chip);
    }
    form.addEventListener('beforetoggle', event => {
      if (event.newState !== 'open') return;
      const bg = this.slide?.background;
      if (bg?.kind === 'linear') {
        set(cssToHex(bg.stops[0].color) ?? '#FFFFFF', cssToHex(bg.stops.at(-1)?.color) ?? '#C7E1FA',
          Math.round(bg.angle * 18000 / Math.PI) / 100);
      } else set(this.solid ?? '#FFFFFF', '#C7E1FA', 45);
    });
    form.addEventListener('input', preview);
    form.addEventListener('submit', event => {
      event.preventDefault();
      form.hidePopover();
      this.actions.background({ kind: 'linear', angle: angle.valueAsNumber * Math.PI / 180, scaled: false,
        stops: [{ offset: 0, color: from.value }, { offset: 1, color: to.value }] }, false);
    });
  }

  private get picture() {
    const bg = this.slide?.background;
    return bg?.kind === 'image' && (bg.embedded || bg.mediaPart) ? bg : undefined;
  }

  // Preview slider movement on the canvas. Commit only once, on change.
  get picturePreview() {
    const fill = this.picture;
    const value = this.transparency.valueAsNumber;
    if (fill && value !== Math.round((1 - (fill.opacity ?? 1)) * 100)) {
      return { ...fill, opacity: 1 - value / 100 };
    }
  }

  private syncPicture() {
    const fill = this.picture;
    button('picture-bg').disabled = !this.slide;
    document.getElementById('picture-bg-options')!.hidden = !fill;
    if (!fill || !this.deck) return;
    const deck = this.deck;
    const fit = (['cover', 'contain', 'stretch'] as const).find(mode => {
      const { crop, inset } = backgroundPlacement(deck, fill.image, mode);
      return crop.every((v, i) => Math.abs(v - fill.crop[i]) < 0.00001 && Math.abs(inset[i] - fill.inset[i]) < 0.00001);
    });
    this.fit.value = fit ?? 'custom';
    this.transparency.value = String(Math.round((1 - (fill.opacity ?? 1)) * 100));
    this.percent.value = this.transparency.value + '%';
  }

  private get palette() { return this.slide?.fontPalette ?? defaultFontPalette; }
  private get solid() {
    const bg = this.slide?.background;
    return bg?.kind === 'solid' ? cssToHex(bg.color) : undefined;
  }

  sync(deck: Presentation | undefined, slide?: EditableSlide, layouts?: SlideLayout[], themeEnabled = false) {
    this.deck = deck;
    this.layouts = layouts ?? [];
    this.slide = slide;
    this.current = this.layouts.find(layout => layout.part === slide?.layoutPart);
    for (const trigger of this.triggers) trigger.disabled = !slide || !this.layouts.length;
    if (!slide && this.gallery.matches(':popover-open')) this.gallery.hidePopover();
    button('reset-layout').disabled = !this.current?.objects.length;
    document.getElementById('master-name')!.textContent = this.current?.masterName ?? '';
    document.getElementById('layout-name')!.textContent = this.current ? layoutName(this.current) : t('无可用版式');
    const color = this.solid;
    const hideMaster = document.getElementById('hide-master') as HTMLInputElement;
    hideMaster.checked = Boolean(slide?.hideMaster);
    hideMaster.disabled = !slide || (!slide.masterObjects?.length && !slide.hideMaster);
    this.custom.disabled = !slide;
    this.custom.value = color ?? '#FFFFFF';
    button('restore-background').disabled = this.master ? slide?.backgroundOverride === undefined : !slide?.customBackground;
    const gradient = slide?.background?.kind === 'linear' ? slide.background : undefined;
    button('gradient-bg').disabled = !slide;
    document.getElementById('gradient-chip')!.style.background = gradient
      ? 'linear-gradient(' + (90 + gradient.angle * 180 / Math.PI) + 'deg,' + gradient.stops.map(stop => stop.color).join(',') + ')' : '';
    document.querySelectorAll<HTMLButtonElement>('#theme-options button').forEach((card, i) => {
      card.disabled = !themeEnabled;
      const accents = themePresets[i].colors.slice(4, 10);
      card.setAttribute('aria-pressed', String(accents.every((hex, index) => this.palette.theme[index + 4].color === '#' + hex)));
    });
    this.syncPicture();
    button('apply-background').disabled = (!color && !gradient && !this.picture) || !deck || deck.slides.length < 2;
    for (const [index, swatch] of this.swatches.entries()) {
      const choice = this.palette.theme[index];
      swatch.disabled = !slide;
      swatch.title = t(themeLabels[index]) + ' · ' + choice.color;
      swatch.style.background = choice.color;
      swatch.setAttribute('aria-pressed', String(choice.color === color));
    }
  }

  private populate() {
    if (!this.deck) return;
    document.getElementById('gallery-title')!.textContent = this.insert ? t('按版式新建幻灯片') : t('更改当前幻灯片版式');
    this.options.replaceChildren();
    let master = '';
    for (const layout of this.layouts) {
      if (layout.masterPart !== master) {
        master = layout.masterPart;
        const heading = document.createElement('div');
        heading.textContent = layout.masterName;
        this.options.append(heading);
      }
      const option = document.createElement('button');
      option.type = 'button';
      option.dataset.layout = layout.type;
      option.title = layoutName(layout);
      option.setAttribute('aria-pressed', String(layout === this.current && !this.insert));
      const preview = document.createElement('canvas');
      const ratio = this.deck.width / this.deck.height;
      const width = Math.min(112, 74 * ratio);
      paintSlide(preview, this.deck, layout, width * 2, width * 2 / ratio, 'gallery');
      preview.style.width = width + 'px';
      preview.setAttribute('aria-hidden', 'true');
      const caption = document.createElement('span');
      caption.textContent = layoutName(layout);
      option.append(preview, caption);
      option.addEventListener('click', () => {
        this.gallery.hidePopover();
        this.actions.layout(layout, this.insert);
      });
      this.options.append(option);
    }
  }
}
