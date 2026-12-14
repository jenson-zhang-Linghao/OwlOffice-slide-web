import { t } from './i18n';
import { objectText, type EditableSlide } from './edit-session';
import type { SlideObject } from './model';
import { selectableIndices, selectionModifier } from './object-selection';

const typeLabel = {
  shape: '形状', picture: '图片', group: '组合', chart: '图表', table: '表格',
} as const;

function labelOf(object: SlideObject, index: number) {
  const text = object.kind === 'shape' ? objectText(object).trim().replace(/\s+/g, ' ') : '';
  return text.slice(0, 100) || object.name || `${t(typeLabel[object.kind])} ${index + 1}`;
}

interface Row { item: HTMLElement; checkbox: HTMLButtonElement; label: HTMLButtonElement; object: SlideObject }

export class SelectionPane {
  open = false;
  private slide?: EditableSlide;
  private locale = '';
  private readonly rows = new Map<number, Row>();
  private readonly collapsed = new WeakSet<SlideObject[]>();

  constructor(private readonly pane: HTMLElement, private readonly list: HTMLUListElement,
    private readonly empty: HTMLElement, private readonly select: (index: number, extend: boolean) => void,
    private readonly context: (event: MouseEvent | KeyboardEvent, index: number, anchor: HTMLElement) => void) {}

  sync(slide: EditableSlide | undefined, indices: ReadonlySet<number>) {
    this.pane.hidden = !this.open || !slide;
    if (this.pane.hidden || !slide) {
      this.slide = undefined;
      return;
    }
    if (this.slide !== slide || this.locale !== document.documentElement.lang) {
      this.locale = document.documentElement.lang;
      this.populate(slide);
    }
    for (const [index, { item, checkbox, label }] of this.rows) {
      const selected = indices.has(index);
      item.toggleAttribute('data-selected', selected);
      checkbox.setAttribute('aria-checked', String(selected));
      label.setAttribute('aria-pressed', String(selected));
    }
  }

  private makeItem(object: SlideObject, index: number, selectable: boolean): HTMLLIElement {
    const name = labelOf(object, index);
    const item = document.createElement('li');
    const row = document.createElement('div');
    row.className = 'selection-row';
    item.append(row);
    const grouped = object.kind === 'group' && !object.diagramPart && object.children.length > 0;
    if (grouped) {
      const children = document.createElement('ul');
      children.className = 'selection-children';
      for (let i = object.children.length - 1; i >= 0; i--) children.append(this.makeItem(object.children[i], i, false));
      const toggle = document.createElement('button');
      toggle.type = 'button';
      toggle.className = 'selection-disclosure';
      toggle.setAttribute('aria-label', t("展开或折叠 {0}", name));
      const setOpen = (open: boolean) => {
        toggle.setAttribute('aria-expanded', String(open));
        children.hidden = !open;
        if (open) this.collapsed.delete(object.children);
        else this.collapsed.add(object.children);
      };
      toggle.addEventListener('click', () => setOpen(children.hidden));
      setOpen(!this.collapsed.has(object.children));
      row.append(toggle);
      item.append(children);
    } else {
      const spacer = document.createElement('span');
      spacer.className = 'selection-disclosure-space';
      row.append(spacer);
    }
    if (!selectable) {
      const label = document.createElement('span');
      label.className = 'selection-child-label';
      label.textContent = name;
      label.title = name;
      row.append(label);
      return item;
    }

    const checkbox = document.createElement('button');
    checkbox.type = 'button';
    checkbox.className = 'selection-check';
    checkbox.setAttribute('role', 'checkbox');
    checkbox.setAttribute('aria-label', t("选择 {0}", name));
    checkbox.addEventListener('click', () => this.select(index, true));
    const label = document.createElement('button');
    label.type = 'button';
    label.className = 'selection-label';
    label.textContent = name;
    label.title = name;
    label.addEventListener('click', (event) => this.select(index, selectionModifier(event)));
    row.addEventListener('contextmenu', (event) => this.context(event, index, label));
    row.addEventListener('keydown', (event) => {
      if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) this.context(event, index, label);
    });
    row.append(checkbox, label);
    this.rows.set(index, { item: row, checkbox, label, object });
    return item;
  }

  private populate(slide: EditableSlide) {
    const focused = document.activeElement;
    const current = Array.from(this.rows.values()).find((row) => row.label === focused || row.checkbox === focused);
    this.slide = slide;
    this.rows.clear();
    const order = selectableIndices(slide).reverse();
    const content = document.createDocumentFragment();
    for (const index of order) content.append(this.makeItem(slide.objects[index], index, true));
    this.empty.hidden = order.length > 0;
    this.list.replaceChildren(content);
    if (current) {
      const row = Array.from(this.rows.values()).find((entry) => entry.object === current.object ||
        (current.object.origin && entry.object.origin?.path === current.object.origin.path));
      if (row) (current.checkbox === focused ? row.checkbox : row.label).focus({ preventScroll: true });
    }
  }
}
