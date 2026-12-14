import { t } from './i18n';
import type { TextStyle } from './model';

export class TextPainter {
  private source?: TextStyle;
  private sample?: TextStyle;
  private repeat = false;

  constructor(private readonly button: HTMLButtonElement, private readonly canvas: HTMLCanvasElement,
    private readonly hint: HTMLElement, apply: (style: TextStyle) => void) {
    button.addEventListener('click', event => {
      if (event.detail === 2 && this.sample) {
        this.repeat = true;
      } else if (this.sample) {
        this.cancel();
        return;
      } else if (this.source) {
        // Explicitly clear optional effects absent from the copied text.
        this.sample = { ...this.source, baseline: this.source.baseline ?? 0, highlight: this.source.highlight ?? null,
          spacing: this.source.spacing ?? 0, caps: this.source.caps ?? 'none', kerning: this.source.kerning ?? 0 };
      }
      this.update();
    });
    const paint = () => {
      if (!this.sample || !this.source) return;
      apply(this.sample);
      if (!this.repeat) this.cancel();
    };
    canvas.addEventListener('click', event => {
      if (event.button === 0) paint();
    });
    document.getElementById('selection-list')!.addEventListener('click', event => {
      if (event.target instanceof Element && event.target.closest('.selection-label')) paint();
    });
    document.addEventListener('keydown', event => {
      if (!this.sample || event.key !== 'Escape' || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      this.cancel();
    }, true);
  }

  sync(source?: TextStyle) {
    this.source = source;
    this.button.disabled = !source && !this.sample;
  }

  cancel() {
    this.sample = undefined;
    this.repeat = false;
    this.update();
  }

  private update() {
    this.button.setAttribute('aria-pressed', String(Boolean(this.sample)));
    this.canvas.toggleAttribute('data-painter', Boolean(this.sample));
    this.hint.hidden = !this.sample;
    this.hint.textContent = this.repeat ? t('连续格式刷 · Esc 退出') : t('选取目标文字或文本框 · Esc 取消');
    this.sync(this.source);
  }
}
