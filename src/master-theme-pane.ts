import { t } from './i18n';
import { CHINESE_FONTS, LATIN_FONTS, fontStack } from './fonts';
import { normalizeHex } from './font-colors';
import { fontKeys, slots, themeChanged, themePresets, type MasterTheme, type ThemeSlot } from './themes';
import type { EditableSlide } from './edit-session';

type Mode = 'fonts' | 'colors';
const el = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;
const labels = ['深色 1', '浅色 1', '深色 2', '浅色 2', '强调色 1', '强调色 2', '强调色 3', '强调色 4',
  '强调色 5', '强调色 6', '超链接', '已访问的超链接'] as const;

export class MasterThemePane {
  private readonly pane = el('master-theme-pane');
  private readonly preview = el('master-theme-preview');
  private readonly reset = el<HTMLButtonElement>('master-theme-reset');
  private master?: EditableSlide;
  private mode: Mode = 'fonts';

  constructor(prepare: () => void, private commit: (next: EditableSlide) => void) {
    for (const mode of ['fonts', 'colors'] as const) {
      el('master-' + mode).onclick = () => {
        if (this.open && this.mode === mode) return this.close();
        prepare();
        if (!this.master?.masterTheme) return;
        this.mode = mode;
        this.pane.hidden = this.preview.hidden = false;
        this.render();
        this.pane.querySelector<HTMLElement>('.master-theme-content')!.scrollTop = 0;
      };
    }
    const dismiss = () => { this.close(); el('master-' + this.mode).focus(); };
    el('close-master-theme').onclick = dismiss;
    this.preview.onpointerdown = event => event.stopPropagation();
    this.preview.oncontextmenu = event => { event.stopPropagation(); event.preventDefault(); };
    this.pane.onkeydown = e => {
      if (e.key === 'Escape') {
        e.preventDefault();
        if (e.target instanceof HTMLInputElement) this.render();
        dismiss();
      } else if (e.key === 'Enter' && e.target instanceof HTMLInputElement && e.target.type === 'text') {
        e.preventDefault();
        e.target.blur();
      }
    };
    for (const key of fontKeys) {
      const select = el<HTMLSelectElement>('theme-' + key);
      const names = key.endsWith('Chinese') ? CHINESE_FONTS : LATIN_FONTS;
      for (const name of names) this.addFont(select, name);
      select.onchange = () => {
        const theme = this.master?.masterTheme;
        if (theme && select.value) this.change({ ...theme, fonts: { ...theme.fonts, [key]: select.value } });
      };
    }
    for (const preset of themePresets) {
      const card = document.createElement('button');
      card.type = 'button';
      for (const hex of preset.colors.slice(4, 10)) {
        const sample = document.createElement('i');
        sample.style.background = '#' + hex;
        card.append(sample);
      }
      card.onclick = () => {
        const theme = this.master?.masterTheme;
        if (!theme) return;
        const colors = { ...theme.colors };
        slots.forEach((slot, i) => colors[slot] = '#' + preset.colors[i]);
        this.change({ ...theme, colors });
      };
      el('master-palettes').append(card);
    }
    for (const slot of slots) this.addColor(slot);
    this.reset.onclick = () => {
      const original = this.master?.source?.original.masterTheme, current = this.master?.masterTheme;
      if (current && original) this.change({ ...current, [this.mode]: original[this.mode] });
    };
  }

  get open() { return !this.pane.hidden; }

  close() {
    this.preview.hidden = this.pane.hidden = true;
    for (const mode of ['fonts', 'colors']) el('master-' + mode).setAttribute('aria-expanded', 'false');
  }

  sync(slide?: EditableSlide) {
    this.master = slide?.design?.kind === 'master' && slide.masterTheme ? slide : undefined;
    el('master-theme-tools').hidden = !this.master;
    if (!this.master) this.close();
    else if (this.open) this.render();
  }

  private change(theme: MasterTheme) {
    if (!this.open || !this.master?.masterTheme) return;
    if (themeChanged(this.master.masterTheme, theme)) this.commit({ ...this.master, masterTheme: theme });
    else this.render();
  }

  private addFont(select: HTMLSelectElement, name: string) {
    const option = new Option(name || t('自动'), name);
    option.style.fontFamily = fontStack(name);
    option.disabled = !name;
    select.add(option);
  }

  private addColor(slot: ThemeSlot) {
    const row = document.createElement('div');
    const name = document.createElement('label');
    const picker = document.createElement('input'), hex = document.createElement('input');
    picker.type = 'color';
    picker.id = 'theme-' + slot;
    name.htmlFor = picker.id;
    hex.id = picker.id + '-hex';
    hex.maxLength = 7;
    hex.spellcheck = false;
    const change = (value: string) => {
      const color = normalizeHex(value), theme = this.master?.masterTheme;
      if (!theme || !color) return this.render();
      this.change({ ...theme, colors: { ...theme.colors, [slot]: color } });
    };
    picker.onchange = () => change(picker.value);
    hex.onchange = () => change(hex.value);
    hex.onfocus = () => hex.select();
    row.append(name, picker, hex);
    el('master-swatches').append(row);
    if (slot.startsWith('accent')) {
      const sample = document.createElement('i');
      sample.style.background = `var(--${slot})`;
      el('proof-accents').append(sample);
    }
  }

  private render() {
    const theme = this.master?.masterTheme, original = this.master?.source?.original.masterTheme;
    if (!theme || !original) return;
    const fonts = this.mode === 'fonts';
    el('master-theme-heading').textContent = fonts ? t('主题字体') : t('主题颜色');
    el('master-font-fields').hidden = !fonts;
    el('master-color-fields').hidden = fonts;
    el('master-fonts').setAttribute('aria-expanded', String(fonts));
    el('master-colors').setAttribute('aria-expanded', String(!fonts));
    this.reset.textContent = fonts ? t('重置主题字体') : t('重置主题颜色');
    this.reset.disabled = !themeChanged(theme, { ...theme, [this.mode]: original[this.mode] });
    for (const key of fontKeys) {
      const name = theme.fonts[key], select = el<HTMLSelectElement>('theme-' + key);
      if (![...select.options].some(o => o.value === name)) this.addFont(select, name);
      for (const option of select.options) if (!option.value) option.textContent = t('自动');
      select.value = name;
      select.style.fontFamily = name ? fontStack(name) : '';
      this.preview.querySelector<HTMLElement>(`[data-face="${key}"]`)!.style.fontFamily = select.style.fontFamily;
    }
    slots.forEach((slot, i) => {
      const hex = el<HTMLInputElement>('theme-' + slot + '-hex');
      const picker = el<HTMLInputElement>('theme-' + slot);
      const label = t(labels[i]);
      picker.labels![0].textContent = label;
      hex.setAttribute('aria-label', label + ' HEX');
      picker.value = hex.value = theme.colors[slot];
      this.preview.style.setProperty('--' + slot, theme.colors[slot]);
    });
    themePresets.forEach((preset, i) => {
      const button = el('master-palettes').children[i] as HTMLButtonElement;
      button.title = preset.name;
      button.setAttribute('aria-label', preset.name);
      button.setAttribute('aria-pressed', String(slots.every((slot, j) => theme.colors[slot] === '#' + preset.colors[j])));
    });
  }
}
