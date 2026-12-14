import { t } from './i18n';
import { bindRibbonPopover } from './home-drawing';
import type { TextFormatting, TextSelectionStyles } from './home-text';
import type { Paragraph, TextBody } from './model';

function measure(input: HTMLInputElement, values: number[], points = true) {
  const first = values[0];
  const mixed = values.some(value => value !== first);
  input.placeholder = mixed ? t('混合') : '';
  input.defaultValue = mixed || first === undefined ? '' : String(points ? Math.round(first * 75) / 100 : first);
  input.value = input.defaultValue;
}

function changed(input: HTMLInputElement) {
  return input.value !== '' && input.value !== input.defaultValue;
}

export class ParagraphTools {
  private readonly spacing = document.querySelector<HTMLFormElement>('#spacing-menu')!;
  private readonly columns = document.querySelector<HTMLFormElement>('#columns-menu')!;
  private readonly vertical = document.getElementById('vertical-menu')!;
  private readonly controls: HTMLButtonElement[];
  private readonly direction = document.getElementById('direction-menu')!;
  private readonly directions = this.direction.querySelectorAll<HTMLButtonElement>('[data-direction]');
  private readonly anchors = this.vertical.querySelectorAll<HTMLButtonElement>('[data-anchor]');
  private readonly presets = this.columns.querySelectorAll<HTMLButtonElement>('[data-columns]');
  private readonly count = this.columns.querySelector<HTMLInputElement>('#column-count')!;
  private paragraphs: Paragraph[] = [];
  private boxes: TextSelectionStyles['boxes'] = [];

  constructor(panel: HTMLElement, format: (style: TextFormatting) => void) {
    this.controls = [this.spacing, this.columns, this.vertical, this.direction].map(menu => {
      const trigger = panel.querySelector<HTMLButtonElement>(`button[popovertarget="${menu.id}"]`)!;
      bindRibbonPopover(trigger, menu);
      return trigger;
    });

    const before = this.spacing.querySelector<HTMLInputElement>('#space-before')!;
    const after = this.spacing.querySelector<HTMLInputElement>('#space-after')!;
    const gap = this.columns.querySelector<HTMLInputElement>('#column-gap')!;
    this.spacing.addEventListener('beforetoggle', event => {
      if (event.newState !== 'open') return;
      measure(before, this.paragraphs.map(p => p.before));
      measure(after, this.paragraphs.map(p => p.after));
    });
    this.spacing.addEventListener('submit', event => {
      event.preventDefault();
      this.spacing.hidePopover();
      if (changed(before) || changed(after)) format({ paragraph: {
        ...(changed(before) && { before: before.valueAsNumber / 0.75 }),
        ...(changed(after) && { after: after.valueAsNumber / 0.75 }),
      } });
    });
    this.spacing.querySelector('[data-zero-spacing]')!.addEventListener('click', () => {
      this.spacing.hidePopover();
      format({ paragraph: { before: 0, after: 0 } });
    });
    for (const button of this.anchors) {
      button.addEventListener('click', () => {
        this.vertical.hidePopover();
        format({ body: { anchor: button.dataset.anchor as 't' | 'ctr' | 'b' } });
      });
    }
    for (const button of this.directions) {
      button.addEventListener('click', () => {
        this.direction.hidePopover();
        format({ body: { direction: button.dataset.direction as TextBody['direction'] } });
      });
    }
    this.columns.addEventListener('beforetoggle', event => {
      if (event.newState !== 'open') return;
      gap.setCustomValidity('');
      measure(this.count, this.boxes.map(({ body }) => body.columns ?? 1), false);
      measure(gap, this.boxes.map(({ body }) => body.columnGap ?? 0));
      this.syncPresets();
    });
    for (const button of this.presets) {
      button.addEventListener('click', () => {
        gap.setCustomValidity('');
        this.count.value = button.dataset.columns!;
        this.syncPresets();
        this.columns.requestSubmit();
      });
    }
    this.columns.addEventListener('input', () => {
      gap.setCustomValidity('');
      this.syncPresets();
    });
    this.columns.addEventListener('submit', event => {
      event.preventDefault();
      const columns = changed(this.count) ? this.count.valueAsNumber : undefined;
      const columnGap = changed(gap) ? gap.valueAsNumber / 0.75 : undefined;
      const tooWide = this.boxes.some(({ body, width }) => {
        const count = columns ?? body.columns ?? 1;
        const spacing = columnGap ?? body.columnGap ?? 0;
        return count > 1 && (count - 1) * spacing + count > width;
      });
      if (tooWide) {
        gap.setCustomValidity(t('所选文本框宽度不足，请减少栏数或栏间距。'));
        gap.reportValidity();
        return;
      }
      this.columns.hidePopover();
      if (columns !== undefined || columnGap !== undefined) format({ body: {
        ...(columns !== undefined && { columns }),
        ...(columnGap !== undefined && { columnGap }),
      } });
    });
  }

  private syncPresets() {
    for (const button of this.presets) button.setAttribute('aria-pressed', String(this.count.value === button.dataset.columns));
  }

  sync(paragraphs: Paragraph[], boxes: TextSelectionStyles['boxes']) {
    this.paragraphs = paragraphs;
    this.boxes = boxes;
    for (const control of this.controls) {
      control.disabled = !boxes.length || !paragraphs.length;
      const menu = control.popoverTargetElement;
      if (control.disabled && menu instanceof HTMLElement && menu.matches(':popover-open')) menu.hidePopover();
    }
    for (const button of this.directions) {
      const selected = boxes.filter(({ body }) => (body.direction ?? 'horz') === button.dataset.direction).length;
      button.setAttribute('aria-pressed', !selected ? 'false' : selected === boxes.length ? 'true' : 'mixed');
    }
    for (const button of this.anchors) {
      const selected = boxes.filter(({ body }) => body.anchor === button.dataset.anchor).length;
      button.setAttribute('aria-pressed', !selected ? 'false' : selected === boxes.length ? 'true' : 'mixed');
    }
  }
}
