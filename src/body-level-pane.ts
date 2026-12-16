import { t } from './i18n';
import { CHINESE_FONTS, LATIN_FONTS, fontFamilyForText, fontStack } from './fonts';
import { cssToHex } from './font-colors';
import { changeList } from './lists';
import type { Paragraph, TextStyle } from './model';
import type { EditableSlide } from './edit-session';
import { previewBodyLevels } from './themes';
import { changeBodyLevel } from './body-levels';

const el = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;
const points = (n: number) => String(Math.round(n * 75) / 100);
const marker = (p: Paragraph) => p.list?.kind === 'number' ? '1.' : p.list?.kind === 'bullet' ? p.list.char : '';

export class BodyLevelPane {
  private readonly pane = el('level-pane');
  private readonly preview = el('level-preview');
  private readonly toggle = el<HTMLButtonElement>('edit-levels');
  private readonly family = el<HTMLSelectElement>('level-font');
  private readonly size = el<HTMLInputElement>('level-size');
  private readonly indent = el<HTMLInputElement>('level-indent');
  private readonly color = el<HTMLInputElement>('level-color');
  private readonly list = el<HTMLSelectElement>('level-marker');
  private readonly reset = el<HTMLButtonElement>('level-reset');
  private readonly rows: HTMLButtonElement[] = [];
  private master?: EditableSlide;
  private index = 0;

  constructor(prepare: () => void, commit: (next: EditableSlide) => void) {
    this.toggle.onclick = () => {
      if (this.open) return this.close();
      prepare();
      this.preview.hidden = this.pane.hidden = false;
      this.toggle.setAttribute('aria-expanded', 'true');
      this.render();
      this.rows[this.index].focus({ preventScroll: true });
    };
    el('close-levels').onclick = () => { this.close(); this.toggle.focus(); };
    this.pane.addEventListener('keydown', e => {
      if (e.key === 'Escape') {
        e.preventDefault();
        this.close();
        this.toggle.focus();
      } else if (e.key === 'Enter' && e.target instanceof HTMLInputElement && e.target.type === 'number') {
        e.preventDefault();
        e.target.blur();
      }
    });
    for (const group of [el('level-list'), this.preview]) {
      group.onkeydown = e => {
        if (e.ctrlKey || e.metaKey || e.altKey) return;
        const index = [...group.children].indexOf(e.target as Element);
        const next = e.key === 'Home' ? 0 : e.key === 'End' ? 8
          : e.key === 'ArrowDown' ? Math.min(index + 1, 8) : e.key === 'ArrowUp' ? Math.max(index - 1, 0) : undefined;
        if (index < 0 || next === undefined) return;
        e.preventDefault();
        const button = group.children[next] as HTMLButtonElement;
        button.focus();
        button.click();
      };
    }
    this.preview.onpointerdown = event => event.stopPropagation();
    this.preview.oncontextmenu = event => { event.stopPropagation(); event.preventDefault(); };
    for (let i = 0; i < 9; i++) {
      const row = document.createElement('button');
      row.type = 'button';
      row.dataset.level = String(i + 1);
      row.append(document.createElement('span'), document.createElement('small'));
      row.onclick = () => { this.index = i; this.render(); };
      const sample = document.createElement('button');
      sample.type = 'button';
      sample.append(document.createElement('span'), document.createElement('span'));
      sample.onclick = () => { this.index = i; this.render(); };
      this.preview.append(sample);
      this.rows.push(row);
      el('level-list').append(row);
    }
    for (const name of new Set([...CHINESE_FONTS, ...LATIN_FONTS])) this.addFont(name);
    const change = (apply: (p: Paragraph) => Paragraph) => {
      const master = this.master, p = master?.bodyLevels?.[this.index];
      if (!master || !p || !this.open) return;
      const next = changeBodyLevel(master, this.index, apply(p));
      if (next !== master) commit(next);
      else this.render();
    };
    const font = (patch: Partial<TextStyle>) => change(p => {
      const style = { ...p.style, ...patch };
      return { ...p, style, defaultStyle: style };
    });
    this.family.onchange = () => font({ font: this.family.value, eastAsianFont: this.family.value,
      fontRef: undefined, eastAsianRef: undefined });
    this.size.onchange = () => {
      const size = this.size.valueAsNumber;
      if (size >= 1 && size <= 4000) font({ size: size / 0.75 });
      else this.render();
    };
    this.color.onchange = () => font({ color: this.color.value, colorScheme: undefined });
    for (const key of ['bold', 'italic'] as const) {
      el('level-' + key).onclick = () => font({ [key]: !this.master?.bodyLevels?.[this.index].style[key] });
    }
    this.indent.onchange = () => change(p => {
      const indent = this.indent.valueAsNumber / 0.75;
      if (!(indent >= 0 && indent <= 4000 / 0.75)) return p;
      return { ...p, indent, firstLineIndent: Math.max(-indent, p.firstLineIndent) };
    });
    this.list.onchange = () => change(p => {
      const value = this.list.value;
      const original = this.master?.source?.original.bodyLevels?.[this.index];
      if (value === 'original' && original) return { ...p, list: original.list, markerStyle: original.markerStyle,
        indent: original.indent, firstLineIndent: original.firstLineIndent };
      return changeList(p, value === 'none' ? null : value === 'number'
        ? { kind: 'number', type: 'arabicPeriod' } : { kind: 'bullet', char: value });
    });
    this.reset.onclick = () => change(p => this.master?.source?.original.bodyLevels?.[this.index] ?? p);
  }

  get open() { return !this.pane.hidden; }

  close() {
    this.preview.hidden = this.pane.hidden = true;
    this.toggle.setAttribute('aria-expanded', 'false');
  }

  sync(slide?: EditableSlide) {
    const master = slide?.design?.kind === 'master' && slide.bodyLevels ? slide : undefined;
    if (master?.design?.owner !== this.master?.design?.owner) this.index = 0;
    this.master = master;
    el('level-tools').hidden = !master;
    if (!master) this.close();
    else if (this.open) this.render();
  }

  private addFont(name: string) {
    const option = new Option(name, name);
    option.style.fontFamily = fontStack(name);
    this.family.add(option);
  }

  private render() {
    const master = this.master;
    if (!master?.bodyLevels) return;
    const levels = previewBodyLevels(master.bodyLevels, master.source?.original.masterTheme, master.masterTheme);
    levels.forEach((p, i) => {
      const row = this.rows[i], label = row.firstElementChild as HTMLElement;
      row.setAttribute('aria-pressed', String(this.index === i));
      const caption = t('第 {0} 级', i + 1);
      label.textContent = [marker(p), caption].filter(Boolean).join('  ');
      label.style.paddingLeft = Math.min(105, Math.max(0, p.indent + p.firstLineIndent) * 0.35) + 'px';
      label.style.fontFamily = fontStack(fontFamilyForText(p.style, caption));
      label.style.fontWeight = p.style.bold ? 'bold' : 'normal';
      label.style.fontStyle = p.style.italic ? 'italic' : 'normal';
      label.style.fontSize = Math.max(12, Math.min(20, p.style.size * 0.48)) + 'px';
      row.lastElementChild!.textContent = points(p.style.size) + ' pt';
      row.style.setProperty('--sample-color', p.style.color);

      // Keep preview labels outside the slide model and the export canvas.
      const sample = this.preview.children[i] as HTMLButtonElement;
      sample.setAttribute('aria-pressed', String(this.index === i));
      sample.style.fontFamily = label.style.fontFamily;
      sample.style.fontSize = `min(8cqh, calc(var(--slide-scale) * ${p.style.size}px))`;
      sample.style.fontWeight = label.style.fontWeight;
      sample.style.fontStyle = label.style.fontStyle;
      sample.style.color = p.style.color;
      const symbol = sample.firstElementChild as HTMLElement;
      symbol.textContent = marker(p);
      symbol.style.color = p.markerStyle?.color ?? '';
      symbol.style.left = `min(58%, calc(var(--slide-scale) * ${Math.max(0, p.indent + p.firstLineIndent)}px))`;
      const content = sample.lastElementChild as HTMLElement;
      content.style.marginLeft = `min(65%, calc(var(--slide-scale) * ${Math.max(p.indent, marker(p) ? p.style.size * .75 : 0)}px))`;
      content.textContent = t('第 {0} 级正文', i + 1);
    });
    const p = levels[this.index];
    const original = this.master?.source?.original.bodyLevels?.[this.index];
    const label = t('第 {0} 级', this.index + 1);
    el('level-current').textContent = label;
    this.reset.disabled = master.bodyLevels[this.index] === original;
    const family = fontFamilyForText(p.style, label);
    if (![...this.family.options].some(o => o.value === family)) this.addFont(family);
    this.family.value = family;
    this.size.value = points(p.style.size);
    this.indent.value = points(p.indent);
    this.color.value = cssToHex(p.style.color) ?? '#000000';
    el('level-bold').setAttribute('aria-pressed', String(p.style.bold));
    el('level-italic').setAttribute('aria-pressed', String(p.style.italic));
    const value = !p.list ? 'none' : p.list.kind === 'number' && p.list.type === 'arabicPeriod' ? 'number' : marker(p);
    this.list.value = [...this.list.options].some(o => o.value === value) ? value : 'original';
  }
}
