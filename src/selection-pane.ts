import { t } from './i18n';
import { manageableObject, objectText, type EditableSlide } from './edit-session';
import type { SlideObject } from './model';
import { selectionModifier } from './object-selection';

const typeLabel = {
  shape: '形状', picture: '图片', group: '组合', chart: '图表', table: '表格',
} as const;

function labelOf(object: SlideObject, index: number) {
  const text = object.kind === 'shape' ? objectText(object).trim().replace(/\s+/g, ' ') : '';
  return object.layerName || text.slice(0, 100) || object.name || `${t(typeLabel[object.kind])} ${index + 1}`;
}

interface Row { item: HTMLElement; checkbox: HTMLButtonElement; label: HTMLButtonElement; object: SlideObject }

type LayerChange = Pick<SlideObject, 'hidden' | 'locked' | 'layerName'>;

function layerButton(action: string, title: string, path: string, run: () => void) {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'layer-action layer-' + action;
  button.title = title;
  button.setAttribute('aria-label', title);
  const icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  icon.setAttribute('viewBox', '0 0 24 24');
  const line = document.createElementNS(icon.namespaceURI, 'path');
  line.setAttribute('d', path);
  icon.append(line);
  button.append(icon);
  button.onclick = run;
  return button;
}

export class SelectionPane {
  private dragging?: number;
  private marker?: HTMLElement;
  open = false;
  private slide?: EditableSlide;
  private locale = '';
  private readonly rows = new Map<number, Row>();
  private readonly collapsed = new WeakSet<SlideObject[]>();

  constructor(private readonly pane: HTMLElement, private readonly list: HTMLUListElement,
    private readonly empty: HTMLElement, private readonly select: (index: number, extend: boolean) => void,
    private readonly context: (event: MouseEvent | KeyboardEvent, index: number, anchor: HTMLElement) => void,
    private readonly change: (index: number, patch: LayerChange) => void,
    private readonly reorder: (from: number, to: number, above: boolean) => void,
    private readonly editChild: (index: number, path: number[], selectOnly: boolean) => void) {}

  sync(slide: EditableSlide | undefined, indices: ReadonlySet<number>, child?: { index: number; path: number[] }) {
    this.pane.hidden = !this.open || !slide;
    if (this.pane.hidden || !slide) {
      this.slide = undefined;
      return;
    }
    if (this.slide !== slide || this.locale !== document.documentElement.lang) {
      this.locale = document.documentElement.lang;
      this.populate(slide);
    }
    for (const row of this.list.querySelectorAll<HTMLElement>('[data-child]')) {
      row.toggleAttribute('data-selected', !!child && row.dataset.child === [child.index, ...child.path].join('.'));
    }
    for (const [index, { item, checkbox, label }] of this.rows) {
      const selected = indices.has(index);
      item.toggleAttribute('data-selected', selected);
      checkbox.setAttribute('aria-checked', String(selected));
      label.setAttribute('aria-pressed', String(selected));
    }
  }

  private makeItem(object: SlideObject, index: number, path: number[] = [], disabled = false): HTMLLIElement {
    const name = labelOf(object, index);
    const item = document.createElement('li');
    const row = document.createElement('div');
    row.className = 'selection-row';
    item.append(row);
    const grouped = object.kind === 'group' && !object.diagramPart && object.children.length > 0;
    if (grouped) {
      const children = document.createElement('ul');
      children.className = 'selection-children';
      for (let i = object.children.length - 1; i >= 0; i--) children.append(this.makeItem(object.children[i], index, [...path, i], disabled || object.locked || object.hidden));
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
    if (path.length) {
      const selectable = !disabled && !object.hidden && !object.locked && !object.origin?.readOnly && object.kind !== 'group';
      row.dataset.child = [index, ...path].join('.');
      const edit = selectable && object.kind === 'shape' && object.editableText;
      const label = document.createElement(selectable ? 'button' : 'span');
      if (selectable) label.onclick = () => this.editChild(index, path, !edit);
      label.className = 'selection-child-label';
      label.textContent = name;
      label.title = edit ? t('编辑组合内文字') : name;
      row.append(label);
      if (selectable) row.append(layerButton('transform', t('选择组合内对象'),
        'M12 2v20M2 12h20M9 5l3-3 3 3M9 19l3 3 3-3M5 9l-3 3 3 3M19 9l3 3-3 3',
        () => this.editChild(index, path, true)));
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
    const blocked = !!(object.locked || object.hidden);
    checkbox.disabled = label.disabled = blocked;
    row.toggleAttribute('data-muted', blocked);
    row.addEventListener('contextmenu', (event) => {
      if (blocked) event.preventDefault();
      else this.context(event, index, label);
    });
    row.addEventListener('keydown', (event) => {
      if (event.key === 'F2' && !object.locked) { event.preventDefault(); rename(); }
      if (blocked) return;
      if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) this.context(event, index, label);
    });
    const rename = () => {
      if (row.querySelector('input')) return;
      const field = document.createElement('input');
      field.value = name;
      field.maxLength = 120;
      field.setAttribute('aria-label', t('重命名对象'));
      label.hidden = true;
      label.after(field);
      let cancel = false;
      field.onkeydown = event => {
        event.stopPropagation();
        if (event.isComposing || !['Enter', 'Escape'].includes(event.key)) return;
        event.preventDefault();
        cancel = event.key === 'Escape';
        field.blur();
      };
      field.onblur = () => {
        const value = field.value.trim();
        label.hidden = false;
        field.remove();
        if (!cancel && value && value !== name) this.change(index, { layerName: value });
      };
      field.focus();
      field.select();
    };
    const pencil = layerButton('rename', t('重命名对象'), 'M4 16L16 4l4 4L8 20H4z M14 6l4 4', rename);
    pencil.disabled = !!object.locked;
    const lock = layerButton('lock', object.locked ? t('解锁对象') : t('锁定对象'),
      'M5 10h14v11H5z M12 14v3 M8 10V7a4 4 0 018 0' + (object.locked ? 'v3' : ''),
      () => this.change(index, { locked: !object.locked }));
    lock.setAttribute('aria-pressed', String(!!object.locked));
    const eye = layerButton('visibility', object.hidden ? t('显示对象') : t('隐藏对象'),
      'M2 12Q12 -2 22 12Q12 26 2 12Z M15 12a3 3 0 11-6 0 3 3 0 116 0' + (object.hidden ? ' M3 3L21 21' : ''),
      () => this.change(index, { hidden: !object.hidden }));
    eye.setAttribute('aria-pressed', String(!object.hidden));
    row.append(checkbox, label, pencil, lock, eye);
    label.draggable = !blocked;
    label.ondragstart = event => {
      if (blocked || !event.dataTransfer) return;
      this.dragging = index;
      event.dataTransfer.effectAllowed = 'move';
      event.dataTransfer.setData('application/x-owl-layer', String(index));
    };
    label.ondragend = () => this.clearDrag();
    row.ondragover = event => {
      if (this.dragging === undefined) return;
      event.preventDefault();
      if (this.marker) delete this.marker.dataset.drop;
      this.marker = row;
      row.dataset.drop = event.clientY < row.getBoundingClientRect().top + row.offsetHeight / 2 ? 'above' : 'below';
    };
    row.ondrop = event => {
      if (this.dragging === undefined) return;
      event.preventDefault();
      const from = this.dragging, above = row.dataset.drop === 'above';
      this.clearDrag();
      this.reorder(from, index, above);
    };
    this.rows.set(index, { item: row, checkbox, label, object });
    return item;
  }

  private clearDrag() {
    if (this.marker) delete this.marker.dataset.drop;
    this.marker = this.dragging = undefined;
  }

  private populate(slide: EditableSlide) {
    this.clearDrag();
    const focused = document.activeElement;
    const current = Array.from(this.rows.values()).find((row) => row.label === focused || row.checkbox === focused);
    this.slide = slide;
    this.rows.clear();
    const order = slide.objects.flatMap((o, i) => manageableObject(slide, o) ? [i] : []).reverse();
    const content = document.createDocumentFragment();
    for (const index of order) content.append(this.makeItem(slide.objects[index], index));
    this.empty.hidden = order.length > 0;
    this.list.replaceChildren(content);
    if (current) {
      const row = Array.from(this.rows.values()).find((entry) => entry.object === current.object ||
        (current.object.origin && entry.object.origin?.path === current.object.origin.path));
      if (row) (current.checkbox === focused ? row.checkbox : row.label).focus({ preventScroll: true });
    }
  }
}
