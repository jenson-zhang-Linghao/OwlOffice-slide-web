import { onLanguageChange, t } from './i18n';
import { defaultFontPalette } from './font-colors';
import { bindRibbonPopover } from './home-drawing';
import { themePresets, type ThemePreset } from './themes';
import type { EditableSlide } from './edit-session';
import type { Presentation } from './model';
import type { SlideLayout } from './pptx';
import { paintSlide } from './render';
import { layoutName } from './slide-design';

interface Actions {
  layout: (layout: SlideLayout, insert: boolean) => void;
  theme: (preset: ThemePreset) => void;
}

const button = (id: string) => document.getElementById(id) as HTMLButtonElement;
export class DesignTools {
  private readonly gallery = document.getElementById('layout-gallery')!;
  private readonly options = document.getElementById('layout-options')!;
  private readonly triggers = ['add-layout', 'change-layout', 'design-layout'].map(button);
  private layouts: SlideLayout[] = [];
  private current?: SlideLayout;
  private slide?: EditableSlide;
  private deck?: Presentation;
  private insert = false;
  private readonly follow = document.getElementById('follow-master') as HTMLInputElement;

  setMasterMode(enabled: boolean) {
    for (const id of ['master-controls', 'master-scope', 'layout-tools']) document.getElementById(id)!.hidden = !enabled;
    for (const trigger of document.querySelectorAll<HTMLButtonElement>('[data-edit-master]')) {
      trigger.toggleAttribute('data-close', enabled);
      trigger.title = enabled ? t('应用更改并返回普通视图（Esc）') : t('编辑当前母版的公共图形与背景');
      trigger.querySelector('.master-action')!.textContent = enabled ? t('关闭母版视图') : t('幻灯片母版');
    }
  }

  private syncScope(slide: EditableSlide) {
    const node = slide.design!;
    const layout = node.kind === 'layout';
    const parent = layout && this.deck?.slides.find(s => s.design?.kind === 'master' && s.design.owner === node.owner);
    const forced = !!parent && !!parent.design?.follow;
    this.follow.checked = forced || !!node.follow;
    // Count the current draft, including layouts edited after "follow master" was selected.
    const children = layout ? [] : this.deck?.slides.filter(s =>
      s.design?.owner === node.owner && s.design.kind === 'layout') ?? [];
    const overrides = children.length ? children.reduce((sum, s) => sum + (s.customBackground
      ? s.design!.uses : node.follow || s.design!.follow ? 0 : s.design!.overrides), 0) : node.overrides;
    this.follow.disabled = (!overrides && !node.follow) || forced;
    this.follow.parentElement!.hidden = !overrides && !node.follow;
    this.follow.parentElement!.title = layout ? t('仅清除此版式关联页的独立背景。') :
      t('关闭母版视图时，移除关联页及其所用版式的独立背景。其他母版不受影响。');
    document.getElementById('master-follow-label')!.textContent = layout
      ? t('清除关联页背景，跟随版式') : t('清除页面和版式背景，跟随母版');
    document.getElementById('master-summary')!.textContent = t('关联 {0} 页 · {1} 页有独立背景', node.uses, overrides);
    const count = node.uses - overrides;
    document.getElementById('master-hint')!.textContent = layout ? (slide.customBackground ? t('独立背景') : t('跟随母版'))
      : count || !node.uses || this.follow.checked ? t('应用后，{0} 页跟随母版背景', count) : t('目前 0 页跟随，勾选上方选项统一背景');
  }

  constructor(private readonly actions: Actions) {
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
  }

  private get palette() { return this.slide?.fontPalette ?? defaultFontPalette; }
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
    if (slide?.design) this.syncScope(slide);
    document.querySelectorAll<HTMLButtonElement>('#theme-options button').forEach((card, i) => {
      card.disabled = !themeEnabled;
      const accents = themePresets[i].colors.slice(4, 10);
      card.setAttribute('aria-pressed', String(accents.every((hex, index) => this.palette.theme[index + 4].color === '#' + hex)));
    });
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
