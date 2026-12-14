import { t } from './i18n';
import { findText, type TextMatch } from './slide-search';
import type { Presentation } from './model';

const get = (id: string) => document.getElementById(id)!;
const button = (id: string) => get(id) as HTMLButtonElement;

export class SearchPane {
  private readonly pane = get('search-pane');
  private readonly input = get('find-input') as HTMLInputElement;
  private readonly replacement = get('replace-input') as HTMLInputElement;
  private readonly exact = get('match-case') as HTMLInputElement;
  private readonly list = get('search-results');
  private readonly message = get('replace-message');
  private deck?: Presentation;
  private editable = false;
  private hits: TextMatch[] = [];
  private current = 0;

  constructor(private readonly jump: (page: number) => void, private readonly repaint: () => void,
    private readonly replace: (hits: TextMatch[], value: string) => number) {
    get('close-search').onclick = () => this.close();
    get('find-prev').onclick = () => this.show(this.current - 1);
    get('find-next').onclick = () => this.show(this.current + 1);
    get('replace-one').onclick = () => this.apply(false);
    get('replace-all').onclick = () => this.apply(true);
    this.input.oninput = this.exact.onchange = () => {
      this.message.textContent = '';
      this.collect();
      this.show(0);
    };
    this.pane.addEventListener('keydown', event => {
      if (event.key === 'Escape') this.close();
      else if (event.key === 'Enter' && !event.isComposing && event.target === this.input) {
        this.show(this.current + (event.shiftKey ? -1 : 1));
      } else if (event.key === 'Enter' && !event.isComposing && event.target === this.replacement) this.apply(false);
      else {
        if (!(event.ctrlKey || event.metaKey)) event.stopPropagation();
        return;
      }
      event.stopPropagation();
      event.preventDefault();
    });
  }

  get active() { return !this.pane.hidden; }
  get match() { return this.active ? this.hits[this.current] : undefined; }

  open(replacing: boolean, query: string) {
    this.pane.hidden = false;
    if (query && !query.includes('\n')) this.input.value = query;
    this.message.textContent = '';
    this.collect();
    this.show(0);
    const input = replacing && this.input.value && this.editable ? this.replacement : this.input;
    input.focus();
    input.select();
  }

  close() {
    if (this.pane.contains(document.activeElement)) get('slide').focus({ preventScroll: true });
    this.pane.hidden = true;
    this.hits = [];
    this.list.replaceChildren();
    this.repaint();
  }

  sync(deck: Presentation | undefined, editable: boolean) {
    if (this.deck === deck && this.editable === editable) return;
    this.deck = deck;
    this.editable = editable;
    button('find').disabled = !deck;
    button('replace').disabled = !editable;
    get('replace-row').hidden = get('replace-actions').hidden = !editable;
    if (!this.active) return;
    this.message.textContent = '';
    this.collect();
    this.render();
  }

  private collect() {
    this.hits = this.deck ? findText(this.deck, this.input.value, this.exact.checked, this.editable) : [];
    this.current = Math.max(0, Math.min(this.current, this.hits.length - 1));
  }

  private show(index: number) {
    const count = this.hits.length;
    this.current = count ? (index + count) % count : 0;
    if (this.match) this.jump(this.match.page);
    this.render();
    this.repaint();
  }

  private apply(all: boolean) {
    if (!this.match || !this.editable || (!all && !this.match.writable)) return;
    const match = this.match;
    const hits = all ? this.hits : [match];
    const skipped = hits.filter(hit => !hit.writable).length;
    const value = this.replacement.value;
    const count = this.replace(hits, value);
    // sync() recomputes the matches when the edit produces a new document.
    const cursor = match.start + (count ? value.length : match.end - match.start);
    const next = this.hits.findIndex(hit => hit.page > match.page || (hit.page === match.page &&
      (hit.order > match.order || (hit.order === match.order && hit.start >= cursor))));
    this.show(all || next < 0 ? 0 : next);
    this.message.textContent = t('已替换 {0} 处', count) + (skipped ? t('，跳过 {0} 处只读内容', skipped) : '');
  }

  refreshLanguage() {
    if (!this.active) return;
    this.message.textContent = '';
    this.render();
  }

  private render() {
    const total = this.hits.length;
    get('find-status').textContent = !this.input.value ? t('输入要查找的内容') : !total ? t('未找到匹配项') :
      t('第 {0} 处，共 {1} 处', this.current + 1, total);
    button('find-prev').disabled = button('find-next').disabled = !total;
    button('replace-one').disabled = !this.match?.writable;
    button('replace-all').disabled = !this.hits.some(hit => hit.writable);
    const from = Math.floor(this.current / 50) * 50;
    const rows = this.hits.slice(from, from + 50).map((hit, offset) => {
      const row = document.createElement('button');
      row.type = 'button';
      const index = from + offset;
      const caption = document.createElement('small');
      caption.textContent = t('第 {0} 张', hit.page + 1) + (this.deck?.slides[hit.page].hidden ? t(' · 已隐藏') : '') +
        (hit.writable ? '' : t(' · 只读'));
      const mark = document.createElement('mark');
      mark.textContent = hit.text.slice(hit.start, hit.end);
      row.append(caption, (hit.start > 12 ? '…' : '') + hit.text.slice(Math.max(0, hit.start - 12), hit.start),
        mark, hit.text.slice(hit.end, hit.end + 20) + (hit.text.length > hit.end + 20 ? '…' : ''));
      row.setAttribute('aria-current', String(index === this.current));
      row.onclick = () => {
        this.show(index);
        this.list.querySelector<HTMLButtonElement>('[aria-current=true]')?.focus({ preventScroll: true });
      };
      return row;
    });
    this.list.replaceChildren(...rows);
    rows[this.current - from]?.scrollIntoView({ block: 'nearest' });
  }
}
