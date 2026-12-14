import { onLanguageChange, t } from './i18n';
import type { Point, Presentation, SlideObject } from './model';
import { resizeHandles, type ResizeHandle } from './object-resize';
import { dragCrop, type Photo } from './picture-edit';

interface CropSession {
  index: number;
  original: Photo;
  draft: Photo;
  drag?: { id: number; start: Point; before: Photo; handle?: ResizeHandle };
}

export class CropEditor {
  private session?: CropSession;
  private readonly overlay = document.getElementById('crop-box')!;
  private readonly controls = document.getElementById('crop-controls')!;
  private readonly paper = document.getElementById('paper')!;

  constructor(private readonly canvas: HTMLCanvasElement, private readonly repaint: () => void,
    private readonly commit: (index: number, original: Photo, result: Photo) => void) {
    for (const [i, handle] of resizeHandles.entries()) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'crop-handle';
      button.dataset.cropHandle = String(i);
      button.style.left = (handle.x + 1) * 50 + '%';
      button.style.top = (handle.y + 1) * 50 + '%';
      onLanguageChange(() => { button.setAttribute('aria-label', t('裁剪{0}', handle.label)); });
      this.overlay.append(button);
    }
    document.getElementById('crop-apply')!.onclick = () => this.finish(true);
    document.getElementById('crop-cancel')!.onclick = () => this.finish(false);
    document.addEventListener('pointerdown', event => {
      if (!this.session || !(event.target instanceof Node)) return;
      if (!this.overlay.contains(event.target) && !this.controls.contains(event.target)) this.finish(true);
    }, true);
    document.addEventListener('keydown', event => {
      const state = this.session;
      if (!state) return;
      if (event.target instanceof Node && this.controls.contains(event.target) && ['Enter', ' '].includes(event.key)) return;
      const arrows: Record<string, Point> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
      if (event.key === 'Escape' || event.key === 'Enter') this.finish(event.key === 'Enter');
      else if (Object.hasOwn(arrows, event.key)) {
        const [x, y] = arrows[event.key], step = event.shiftKey ? 10 : 1;
        const handle = this.handle(event.target);
        state.draft = dragCrop(state.draft, [x * step, y * step], handle);
        this.repaint();
      } else {
        if (event.key === 'Tab') return;
        if (event.metaKey || event.ctrlKey) this.finish(true);
        else event.stopPropagation();
        return;
      }
      event.preventDefault();
      event.stopPropagation();
    }, true);
    document.addEventListener('focusin', event => {
      if (!this.session || !(event.target instanceof Node)) return;
      if (!this.overlay.contains(event.target) && !this.controls.contains(event.target)) this.finish(true, false);
    });
    this.overlay.addEventListener('pointerdown', event => {
      const state = this.session;
      if (!state || event.button !== 0 || !event.isPrimary) return;
      event.stopPropagation();
      event.preventDefault();
      state.drag = { id: event.pointerId, start: [event.clientX, event.clientY],
        before: state.draft, handle: this.handle(event.target) };
      this.overlay.setPointerCapture(event.pointerId);
    });
    const move = (event: PointerEvent) => {
      const state = this.session, drag = state?.drag;
      if (!state || !drag || event.pointerId !== drag.id) return;
      const offset: Point = [(event.clientX - drag.start[0]) / this.scale[0], (event.clientY - drag.start[1]) / this.scale[1]];
      state.draft = dragCrop(drag.before, offset, drag.handle);
      this.repaint();
    };
    this.overlay.addEventListener('pointermove', move);
    this.overlay.addEventListener('pointerup', event => {
      move(event);
      if (this.session?.drag?.id === event.pointerId) this.session.drag = undefined;
    });
    this.overlay.addEventListener('lostpointercapture', event => {
      if (this.session?.drag?.id !== event.pointerId) return;
      this.session.draft = this.session.drag.before;
      this.session.drag = undefined;
      this.repaint();
    });
    this.overlay.addEventListener('dblclick', () => this.finish(true));
    this.overlay.addEventListener('contextmenu', event => { event.preventDefault(); event.stopPropagation(); });
  }

  private scale: Point = [1, 1];
  private handle(target: EventTarget | null) {
    return target instanceof HTMLElement ? resizeHandles[Number(target.dataset.cropHandle)] : undefined;
  }

  get index() { return this.session?.index; }

  start(index: number, photo: Photo) {
    this.session = { index, original: photo, draft: photo };
    this.overlay.hidden = this.controls.hidden = false;
    this.paper.setAttribute('data-cropping', '');
    this.overlay.focus({ preventScroll: true });
    this.controls.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    this.repaint();
  }

  finish(apply: boolean, refocus = true) {
    const state = this.session;
    if (!state) return;
    this.session = undefined;
    this.overlay.hidden = this.controls.hidden = true;
    this.paper.removeAttribute('data-cropping');
    if (apply && state.original !== state.draft) this.commit(state.index, state.original, state.draft);
    if (refocus) this.canvas.focus({ preventScroll: true });
    this.repaint();
  }

  preview(objects: SlideObject[], deck: Presentation) {
    const state = this.session;
    if (!state) return objects;
    const sx = this.canvas.clientWidth / deck.width, sy = this.canvas.clientHeight / deck.height;
    this.scale = [sx, sy];
    const { x, y, width, height, rotation } = state.draft.frame;
    Object.assign(this.overlay.style, { left: x * sx + 'px', top: y * sy + 'px', width: width * sx + 'px',
      height: height * sy + 'px', transform: 'rotate(' + rotation + 'rad)' });
    const cursors = ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'];
    for (const [index, handle] of resizeHandles.entries()) {
      const direction = Math.round((Math.atan2(handle.y, handle.x) + rotation) * 4 / Math.PI);
      (this.overlay.children[index] as HTMLElement).style.cursor = cursors[(direction % 4 + 4) % 4];
    }
    const next = objects.slice();
    next[state.index] = state.draft;
    return next;
  }
}
