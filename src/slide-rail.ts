import { t } from './i18n';
import type { Slide } from './model';
import { range, selectSlides } from './slide-batch';

export class SlideRail {
  selected = [0];
  private anchor = 0;
  private readonly collapsed = new Set<string>();
  private readonly headings = new Map<string, HTMLButtonElement>();

  constructor(private readonly container: HTMLElement, private readonly buttons: HTMLButtonElement[],
    private readonly show: (index: number, scroll: boolean, preserve: boolean, selection?: number[]) => void,
    private readonly menu: (x: number, y: number, index: number) => boolean) {}

  reset() {
    this.collapsed.clear();
    this.anchor = 0;
    this.selected = [0];
  }

  targets(index: number) {
    return this.selected.includes(index) ? this.selected : [index];
  }

  pick(index: number, event: MouseEvent | KeyboardEvent) {
    const next = selectSlides(this.selected, this.anchor, index, event.shiftKey, event.ctrlKey || event.metaKey);
    const current = next.includes(index) ? index : next.at(-1)!;
    const anchor = event.shiftKey ? this.anchor : current;
    this.show(current, event instanceof KeyboardEvent, false, next);
    this.anchor = anchor;
    this.buttons[current]?.focus({ preventScroll: true });
  }

  sync(index: number, selected: number[] = [index]) {
    this.anchor = index;
    this.selected = selected;
    const chosen = new Set(selected);
    const id = this.buttons[index]?.dataset.section;
    if (id && this.collapsed.has(id)) this.toggle(id);
    this.buttons.forEach((button, i) => button.setAttribute('aria-pressed', String(chosen.has(i))));
  }

  private toggle(id: string) {
    if (this.collapsed.has(id)) this.collapsed.delete(id);
    else this.collapsed.add(id);
    const hidden = this.collapsed.has(id);
    this.headings.get(id)?.setAttribute('aria-expanded', String(!hidden));
    for (const button of this.buttons) if (button.dataset.section === id) button.hidden = hidden;
  }

  add(button: HTMLButtonElement, slides: Slide[], index: number) {
    if (index === 0) this.headings.clear();
    const section = slides[index].section;
    if (section) {
      button.dataset.section = section.id;
      button.hidden = this.collapsed.has(section.id);
      if (section.id !== slides[index - 1]?.section?.id) {
        let end = index;
        while (end + 1 < slides.length && slides[end + 1].section?.id === section.id) end++;
        const row = document.createElement('div');
        row.className = 'slide-section';
        const toggle = document.createElement('button');
        toggle.type = 'button';
        toggle.className = 'section-toggle';
        toggle.setAttribute('aria-label', t('展开或折叠 ') + section.name);
        toggle.setAttribute('aria-expanded', String(!button.hidden));
        toggle.onclick = () => this.toggle(section.id);
        this.headings.set(section.id, toggle);
        const heading = document.createElement('button');
        heading.type = 'button';
        heading.className = 'section-heading';
        heading.textContent = section.name;
        heading.title = section.name + t(' · 选择本节全部幻灯片');
        heading.onclick = () => this.show(index, false, false, range(index, end));
        row.oncontextmenu = event => {
          this.show(index, false, false, range(index, end));
          if (this.menu(event.clientX, event.clientY, index)) event.preventDefault();
        };
        const count = document.createElement('small');
        count.textContent = String(end - index + 1);
        row.append(toggle, heading, count);
        this.container.append(row);
      }
    }
    button.onclick = event => this.pick(index, event);
    this.container.append(button);
    this.buttons.push(button);
  }
}
