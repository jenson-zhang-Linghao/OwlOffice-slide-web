import { t } from './i18n';
import type { Slide, SlideComment } from './model';
import { commentPage, reviseComments } from './review-data';

const get = (id: string) => document.getElementById(id)!;
const button = (id: string) => get(id) as HTMLButtonElement;
interface Host {
  prepare: () => void;
  notes: (text: string, continuing: boolean) => void;
  comments: (items: SlideComment[]) => void;
  navigate: (page: number) => void;
  save: () => void;
}

export class ReviewTools {
  private pane = get('comment-pane');
  private panel = get('notes-panel');
  private form = get('comment-form') as HTMLFormElement;
  private notes = get('speaker-notes') as HTMLTextAreaElement;
  private author = get('comment-author') as HTMLInputElement;
  private input = get('comment-text') as HTMLTextAreaElement;
  private slide?: Slide;
  private page = -1;
  private editing = -1;
  private name = '';
  private typing = false;

  constructor(private host: Host) {
    for (const prefix of ['toggle-', 'status-']) {
      button(prefix + 'notes').onclick = () => this.toggleNotes();
      button(prefix + 'comments').onclick = () => this.showComments(this.pane.hidden);
    }
    button('close-notes').onclick = () => this.toggleNotes();
    button('close-comments').onclick = () => this.closeComments();
    button('add-comment').onclick = () => {
      this.showComments(true);
      this.resetForm();
      this.input.focus();
    };
    this.notes.oninput = () => {
      this.host.notes(this.notes.value, this.typing);
      this.typing = true;
    };
    this.notes.onblur = () => { this.typing = false; };
    this.notes.onkeydown = e => {
      if (e.isComposing) return;
      if (e.key === 'Escape') this.toggleNotes();
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        this.host.save();
        this.typing = false;
      }
    };
    this.form.onsubmit = e => {
      e.preventDefault();
      if (!this.slide || this.slide.commentsLocked || !this.input.value.trim()) return;
      if (this.editing < 0) this.name = this.author.value.trim() || t('作者');
      const items = reviseComments(this.slide.comments ?? [], this.editing, this.input.value, this.name, new Date().toISOString());
      this.host.comments(items);
      this.resetForm();
      get('comment-list').lastElementChild?.scrollIntoView({ block: 'nearest' });
    };
    button('comment-cancel').onclick = () => this.resetForm();
    this.pane.onkeydown = e => {
      e.stopPropagation();
      if (e.isComposing) return;
      if (e.key === 'Escape') this.closeComments();
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        this.form.requestSubmit();
      }
    };
  }

  private resetForm() {
    this.editing = -1;
    this.author.value = this.name;
    this.author.disabled = false;
    this.input.value = '';
    button('comment-submit').textContent = t('添加批注');
  }

  private toggleNotes() {
    this.panel.hidden = !this.panel.hidden;
    this.syncButtons();
    (this.panel.hidden ? get('slide') : this.notes).focus({ preventScroll: true });
  }

  closeComments() {
    this.showComments(false);
  }

  private showComments(open: boolean) {
    if (open) this.host.prepare();
    this.pane.hidden = !open;
    this.syncButtons();
    if (open) this.render();
  }

  private syncButtons() {
    for (const prefix of ['toggle-', 'status-']) {
      button(prefix + 'comments').setAttribute('aria-expanded', String(!this.pane.hidden));
      button(prefix + 'notes').setAttribute('aria-expanded', String(!this.panel.hidden));
    }
  }

  sync(slides: Slide[] | undefined, page: number, enabled: boolean) {
    const slide = slides?.[page];
    const changed = this.page !== page || this.slide?.comments !== slide?.comments || this.slide?.commentsLocked !== slide?.commentsLocked;
    if (changed) this.resetForm();
    this.page = page;
    this.slide = slide;
    this.notes.disabled = !enabled;
    const text = slide?.notes ?? '';
    if (this.notes.value !== text) this.notes.value = text;
    for (const id of ['toggle-notes', 'toggle-comments', 'status-notes', 'status-comments']) button(id).disabled = !enabled;
    button('add-comment').disabled = !enabled || !!slide?.commentsLocked;
    get('comment-count').textContent = slide?.comments?.length ? String(slide.comments.length) : '';
    get('status-notes').classList.toggle('has-notes', !!text);
    for (const direction of [-1, 1] as const) {
      const b = button(direction === -1 ? 'comment-prev' : 'comment-next');
      const next = enabled && slides ? commentPage(slides, page, direction) : undefined;
      b.disabled = next === undefined;
      b.onclick = () => {
        if (next === undefined) return;
        this.host.navigate(next);
        this.showComments(true);
      };
    }
    if (!slides) {
      this.panel.hidden = this.pane.hidden = true;
      this.syncButtons();
    }
    if (!this.pane.hidden && changed) this.render();
  }

  refreshLanguage() {
    button('comment-submit').textContent = this.editing < 0 ? t('添加批注') : t('保存修改');
    if (!this.pane.hidden) this.render();
  }

  private render() {
    const list = get('comment-list');
    list.replaceChildren();
    const items = this.slide?.comments ?? [];
    const locked = !!this.slide?.commentsLocked;
    this.form.hidden = locked;
    get('comments-title').textContent = t("批注 · 第 {0} 张", this.page + 1);
    if (!items.length || locked) {
      const hint = document.createElement('p');
      hint.textContent = locked ? t('此页包含复杂批注，已保留原始数据。') : t('此页暂无批注');
      list.append(hint);
    }
    items.forEach((item, i) => {
      const card = document.createElement('article');
      const author = document.createElement('strong');
      author.textContent = item.author;
      card.append(author);
      if (item.date && Number.isFinite(Date.parse(item.date))) {
        const date = document.createElement('time');
        date.textContent = new Date(item.date).toLocaleString(document.documentElement.lang);
        card.append(date);
      }
      const body = document.createElement('p');
      body.textContent = item.text;
      card.append(body);
      if (!locked) {
        const edit = document.createElement('button');
        edit.textContent = t('编辑');
        edit.onclick = () => {
          this.editing = i;
          this.input.value = item.text;
          this.author.value = item.author;
          this.author.disabled = true;
          button('comment-submit').textContent = t('保存修改');
          this.input.focus();
        };
        const remove = document.createElement('button');
        remove.textContent = t('删除');
        remove.onclick = () => this.host.comments(items.filter((_, index) => index !== i));
        card.append(edit, remove);
      }
      list.append(card);
    });
  }
}
