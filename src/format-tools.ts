import { t } from './i18n';
import type { Frame, SlideObject } from './model';
import { selectionFrame } from './object-resize';
import { setDimension, unitsPerCm, type Dimension } from './object-format';
import { bindRibbonPopover, shapeNames, shapePreview } from './home-drawing';
import { canCrop } from './picture-edit';

const get = (id: string) => document.getElementById(id)!;
const fields: Dimension[] = ['width', 'height', 'x', 'y', 'rotation'];
const input = (key: Dimension) => get('format-' + key) as HTMLInputElement;

export class FormatTools {
  private readonly lock = get('lock-ratio') as HTMLInputElement;
  private readonly tab = get('tab-format') as HTMLButtonElement;
  private picture = false;
  private hasSelection = false;

  constructor(private readonly frames: () => Map<number, Frame>,
    transform: (frames: ReadonlyMap<number, Frame>) => void, mask: (geometry: string) => void) {
    const masks = get('crop-shapes');
    bindRibbonPopover(get('crop-shape') as HTMLButtonElement, masks);
    for (const name of ['rect', 'roundRect', 'ellipse', 'triangle', 'diamond', 'hexagon', 'chevron', 'rightArrow', 'flowChartTerminator'] as const) {
      const button = document.createElement('button');
      button.type = 'button';
      button.dataset.mask = name;
      button.append(shapePreview(name), shapeNames[name]);
      button.addEventListener('click', () => {
        masks.hidePopover();
        mask(name);
      });
      masks.append(button);
    }
    for (const key of fields) {
      const field = input(key);
      field.addEventListener('keydown', event => {
        if (event.key === 'Escape') this.populate();
        if (event.key === 'Enter' || event.key === 'Escape') {
          event.preventDefault();
          field.blur();
        }
      });
      field.addEventListener('change', () => {
        if (field.value && field.validity.valid) {
          const value = field.valueAsNumber * (key === 'rotation' ? Math.PI / 180 : unitsPerCm);
          transform(setDimension(this.frames(), key, value, this.lock.checked));
        }
        this.populate();
      });
    }
  }

  sync(selected: SlideObject | undefined, count: number) {
    this.tab.hidden = !count;
    if (!count && this.tab.getAttribute('aria-selected') === 'true') get('tab-home').click();
    const picture = selected?.kind === 'picture';
    this.tab.textContent = picture ? t('图片格式') : t('对象格式');
    get('picture-tools').hidden = !picture;
    const masks = get('crop-shapes');
    if (!picture && masks.matches(':popover-open')) masks.hidePopover();
    for (const button of masks.querySelectorAll('button')) {
      button.setAttribute('aria-pressed', String(picture && (selected.geometry ?? 'rect') === button.dataset.mask));
    }
    const allowed = canCrop(selected);
    for (const id of ['crop-picture', 'crop-fill', 'crop-reset']) {
      const button = get(id) as HTMLButtonElement;
      button.disabled = !allowed || (id === 'crop-reset' && !selected.fill.crop.some(Boolean));
      if (id === 'crop-picture') button.title = allowed ? t('拖动手柄裁剪图片') : t('不支持裁剪平铺或带内边距的图片');
    }
    for (const button of document.querySelectorAll<HTMLButtonElement>('[data-format-action]')) button.disabled = !count;
    if (!this.hasSelection || this.picture !== picture || this.lock.disabled) this.lock.checked = picture;
    this.picture = picture;
    this.hasSelection = Boolean(count);
    this.populate();
  }

  private populate() {
    const frames = this.frames();
    const target = selectionFrame(frames.values());
    const angled = frames.size > 1 && Array.from(frames.values()).some(frame => Math.abs(Math.sin(2 * frame.rotation)) > 1e-7);
    this.lock.disabled = angled;
    if (angled) this.lock.checked = true;
    this.lock.title = angled ? t('多选包含倾斜对象时只能等比缩放') : '';
    for (const key of fields) {
      const el = input(key);
      el.disabled = !target || (key === 'rotation' && frames.size > 1) ||
        ((key === 'width' || key === 'height') && !target[key]);
      el.value = !target || (key === 'rotation' && frames.size > 1) ? '' :
        String(key === 'rotation' ? Math.round(target.rotation * 1800 / Math.PI) / 10 : Math.round(target[key] * 100 / unitsPerCm) / 100);
    }
  }
}
