import { t } from './i18n';
import type { Presentation } from './model';

interface ShowHost {
  deck: () => Presentation | undefined;
  page: () => number;
  present: (fromStart: boolean) => Promise<void>;
  adjacent: (from: number, step: -1 | 1) => number | undefined;
  go: (page: number) => void;
}

const get = (id: string) => document.getElementById(id)!;
const button = (id: string) => get(id) as HTMLButtonElement;

export function bindSlideShow(host: ShowHost) {
  const stage = get('stage'), controls = get('show-controls'), counter = get('show-number');
  const jump = get('show-jump') as HTMLSelectElement;
  const active = () => document.fullscreenElement === stage;
  let digits = '', timeout = 0;
  const wake = () => {
    stage.removeAttribute('data-idle');
    clearTimeout(timeout);
    timeout = window.setTimeout(() => { if (active()) stage.setAttribute('data-idle', ''); }, 2800);
  };
  const blank = (color?: string) => {
    if (!color || stage.dataset.blank === color) delete stage.dataset.blank;
    else stage.dataset.blank = color;
    for (const name of ['black', 'white']) button('show-' + name).setAttribute('aria-pressed', String(stage.dataset.blank === name));
  };
  const reset = () => {
    digits = '';
    counter.hidden = true;
  };
  function sync() {
    if (!active()) return;
    const page = host.page();
    jump.value = String(page);
    button('show-prev').disabled = host.adjacent(page, -1) === undefined;
    button('show-next').disabled = host.adjacent(page, 1) === undefined;
  }
  const go = (index?: number) => {
    reset();
    blank();
    if (index !== undefined) host.go(index);
    get('slide').focus({ preventScroll: true });
    sync();
  };
  const step = (delta: -1 | 1) => go(host.adjacent(host.page(), delta));
  const exit = () => { if (active()) void document.exitFullscreen(); };
  button('show-exit').onclick = exit;
  button('show-prev').onclick = () => step(-1);
  button('show-next').onclick = () => step(1);
  jump.onchange = () => go(Number(jump.value));
  for (const color of ['black', 'white']) button('show-' + color).onclick = () => {
    blank(color);
    get('slide').focus();
  };
  document.addEventListener('fullscreenchange', () => {
    reset();
    blank();
    jump.replaceChildren();
    controls.hidden = !active();
    if (!active()) {
      clearTimeout(timeout);
      stage.removeAttribute('data-idle');
      return;
    }
    const slides = host.deck()?.slides ?? [];
    slides.forEach((slide, index) => {
      const option = new Option(`${index + 1} / ${slides.length}${slide.hidden ? t('（隐藏）') : ''}`, String(index));
      option.disabled = !!slide.hidden;
      jump.add(option);
    });
    sync();
    wake();
  });
  stage.addEventListener('pointermove', () => { if (active()) wake(); });
  get('viewport').addEventListener('click', () => {
    if (!active()) return;
    if (stage.dataset.blank) blank();
    else step(1);
    wake();
  });
  stage.addEventListener('contextmenu', e => {
    if (!active() || controls.contains(e.target as Node)) return;
    e.preventDefault();
    step(-1);
    wake();
  });
  document.addEventListener('keydown', e => {
    const deck = host.deck();
    if (!deck || e.isComposing || e.metaKey || e.ctrlKey || e.altKey) return;
    if (!active()) {
      if (e.key === 'F5') {
        e.preventDefault();
        void host.present(!e.shiftKey);
      }
      return;
    }
    if (e.key === 'Tab' || (e.target === jump && e.key !== 'Escape') ||
      (e.target instanceof HTMLButtonElement && ['Enter', ' '].includes(e.key))) {
      e.stopPropagation();
      wake();
      return;
    }
    const key = e.key.toLowerCase();
    e.stopPropagation();
    e.preventDefault();
    if (/^[0-9]$/.test(key) || (digits && key === 'backspace')) {
      digits = key === 'backspace' ? digits.slice(0, -1) : (digits + key).slice(-6);
      counter.textContent = digits;
      counter.hidden = !digits;
      return;
    }
    if (key === 'enter' && digits) {
      const index = Number(digits) - 1;
      if (deck.slides[index] && !deck.slides[index].hidden) go(index);
      else { reset(); counter.hidden = false; counter.textContent = t('页码无效或该页已隐藏'); }
      return;
    }
    reset();
    if (key === 'escape') exit();
    else if (key === 'b' || key === '.') blank('black');
    else if (key === 'w' || key === ',') blank('white');
    else if (key === 'home') go(host.adjacent(-1, 1));
    else if (key === 'end') go(host.adjacent(deck.slides.length, -1));
    else if (['arrowleft', 'arrowup', 'pageup', 'backspace', 'p'].includes(key)) step(-1);
    else if (['arrowright', 'arrowdown', 'pagedown', 'enter', ' ', 'n'].includes(key)) step(1);
  }, true);
  return sync;
}
