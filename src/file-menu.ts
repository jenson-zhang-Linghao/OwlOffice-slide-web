import { t } from './i18n';
import './file-menu.css';
import { deleteDraft, DraftSession, listDrafts, readDraft, type Draft, type DraftInfo } from './drafts';
import type { EditSession } from './edit-session';
import type { Presentation } from './model';
import { exportName, exportSlides, type ExportKind } from './slide-export';

const get = (id: string) => document.getElementById(id)!;
const button = (id: string) => get(id) as HTMLButtonElement;
const input = (id: string) => get(id) as HTMLInputElement;
const preference = 'slide.autoSave';
const recent = 'slide.unsavedDraft';

interface Host {
  deck: () => Presentation | undefined;
  embedded: boolean;
  saveTarget: () => { kind: 'app' | 'download' } | { kind: 'file'; name?: string };
  saveAs: () => void;
  browsing: () => boolean;
  page: () => number;
  prepare: () => void;
  download: (name: string) => Promise<void>;
  restore: (draft: Draft) => void;
  error: (message: string) => void;
}

export function downloadBlob(blob: Blob, name: string) {
  const link = document.createElement('a');
  const url = URL.createObjectURL(blob);
  link.href = url;
  link.download = name;
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 30000);
}

export class FileMenu {
  private menu = get('file-menu');
  private trigger = button('file-button');
  private toggle = input('auto-save');
  private draft?: DraftSession;
  private session?: EditSession;
  private exporting = false;
  private filename = '';
  private lastSave = false;
  private busy = false;
  private version = 0;
  private feedbackTimer?: number;
  private channel?: BroadcastChannel;

  constructor(private host: Host) {
    if (host.embedded) this.toggle.checked = false;
    else try { this.toggle.checked = localStorage.getItem(preference) !== 'off'; } catch { /* Private browsing. */ }
    if (!host.embedded && typeof BroadcastChannel !== 'undefined') {
      try {
        this.channel = new BroadcastChannel('owloffice-slide.drafts');
        this.channel.onmessage = ({ data }) => {
          const draft = this.draft;
          if (!draft?.info || draft.info.id !== data?.id || draft.info.revision !== data.revision) return;
          draft.detach();
          try { if (sessionStorage.getItem(recent) === data.id) this.dismiss(); } catch { /* Optional hint. */ }
          this.feedback(t('其他窗口已更改或删除草稿。再次保存草稿将创建新副本。'));
        };
      } catch { /* Some browsers restrict messaging in private windows. */ }
    }
    this.menu.onbeforetoggle = e => {
      if (e.newState !== 'open') return;
      this.host.prepare();
      input('save-name').value = exportName(this.filename);
      this.showDrafts(false);
    };
    this.menu.ontoggle = () => {
      const open = this.menu.matches(':popover-open');
      this.trigger.setAttribute('aria-expanded', String(open));
      if (open) {
        this.menu.style.top = this.trigger.getBoundingClientRect().bottom + 4 + 'px';
        button('file-current').focus({ preventScroll: true });
      }
    };
    this.menu.onkeydown = e => e.stopPropagation();
    button('file-current').onclick = () => this.showDrafts(false);
    button('file-drafts').onclick = () => this.showDrafts(true);
    for (const [id, action] of [['file-new', 'new-deck'], ['file-open', 'open'], ['file-save-pptx', 'save']]) {
      button(id).onclick = () => { this.menu.hidePopover(); button(action).click(); };
    }
    button('save-elsewhere').onclick = () => {
      this.menu.hidePopover();
      this.host.saveAs();
    };
    get('save-as').onsubmit = e => {
      e.preventDefault();
      if (button('save-copy').disabled) return;
      this.menu.hidePopover();
      void host.download(exportName(input('save-name').value));
    };
    this.toggle.onchange = () => {
      try { localStorage.setItem(preference, this.toggle.checked ? 'on' : 'off'); }
      catch { this.message(t('此设置仅在当前页面有效。')); }
      this.draft?.setEnabled(this.toggle.checked);
    };
    button('file-save').onclick = () => { void this.draft?.flush(true); };
    for (const b of this.menu.querySelectorAll<HTMLButtonElement>('[data-export]')) {
      b.onclick = () => { void this.export(b.dataset.export as ExportKind); };
    }
    button('dismiss-draft').onclick = () => this.dismiss();
    document.addEventListener('visibilitychange', () => {
      if (document.hidden) void this.flush();
    });
    window.addEventListener('pagehide', () => { void this.flush(); });
  }

  private message(message = '') {
    const label = get('file-message');
    label.hidden = !message;
    label.textContent = message;
  }

  private dismiss() {
    get('draft-hint').hidden = true;
    if (this.host.embedded) return;
    try { sessionStorage.removeItem(recent); } catch { /* Drafts remain accessible in the menu. */ }
  }

  async suggestRecovery() {
    try {
      const id = sessionStorage.getItem(recent);
      if (!id) return;
      const version = this.version;
      const info = (await listDrafts()).find(item => item.id === id);
      if (!info || version !== this.version || this.session?.dirty) return;
      get('draft-hint').querySelector('span')!.textContent = t('上次编辑的 ') + info.name;
      get('draft-hint').hidden = false;
      button('recover-draft').onclick = () => { void this.openDraft(info); };
    } catch { /* A storage error is reported when a draft is requested. */ }
  }

  opened(session: EditSession | undefined, filename: string, info?: DraftInfo) {
    if (this.version++) this.dismiss();
    if (info) {
      try { sessionStorage.setItem(recent, info.id); } catch { /* Recovery via the draft list still works. */ }
    }
    this.lastSave = false;
    get('save-feedback').hidden = true;
    this.filename = filename;
    this.session = session;
    this.draft = undefined;
    if (session && !this.host.embedded) {
      let previous = info;
      const draft = new DraftSession(session, filename, info, this.toggle.checked, () => {
        if (previous && draft.info?.id === previous.id && draft.info.revision !== previous.revision) {
          this.channel?.postMessage({ id: previous.id, revision: previous.revision });
        }
        previous = draft.info;
        if (this.draft !== draft) return;
        if (draft.state === 'failed') this.host.error(draft.error);
        if ((draft.state === 'saved' || draft.state === 'pending') && draft.info) {
          try {
            if (session.dirty) sessionStorage.setItem(recent, draft.info.id);
            else sessionStorage.removeItem(recent);
          } catch { /* Session hints are optional. */ }
        }
        if (!this.trigger.disabled) this.update();
      });
      this.draft = draft;
    }
  }

  flush() { return this.draft?.flush(); }
  get currentSaved() { return !!this.draft?.upToDate; }

  sync(blocked: boolean, saving: boolean) {
    this.trigger.disabled = blocked;
    this.busy = saving;
    if (blocked) {
      if (this.menu.matches(':popover-open')) this.menu.hidePopover();
      return;
    }
    this.draft?.sync(this.host.page());
    if (this.session?.dirty) get('draft-hint').hidden = true;
    this.update();
  }

  saved(name?: string) {
    this.lastSave = true;
    this.feedback(this.session?.dirty ? t('已保存上一版，仍有新更改。') : name ? t('已保存到 {0}', name) : t('已保存'));
    if (name) {
      this.filename = name;
      if (this.draft) this.draft.name = name;
      get('filename').textContent = get('filename').title = name;
    }
    if (!this.session?.dirty) this.dismiss();
    else if (this.draft?.upToDate && this.draft.info) {
      try { sessionStorage.setItem(recent, this.draft.info.id); } catch { /* Optional recovery hint. */ }
    }
  }

  feedback(message: string) {
    const feedback = get('save-feedback');
    feedback.textContent = message;
    feedback.hidden = false;
    clearTimeout(this.feedbackTimer);
    this.feedbackTimer = window.setTimeout(() => { feedback.hidden = true; }, 2200);
  }

  private update() {
    const draft = this.draft;
    const status = get('edit-status');
    const state = draft?.state;
    const summary = !draft ? t('只读浏览') : state === 'failed' ? t('草稿保存失败') : state === 'saving' ? t('正在保存草稿…')
      : state === 'pending' ? t('等待保存') : state === 'saved' ? t('已存本地草稿') : this.toggle.checked ? t('编辑后保存') : t('自动保存已关');
    get('draft-state').textContent = summary;
    status.toggleAttribute('data-error', state === 'failed');
    const locked = this.host.browsing();
    const target = this.host.saveTarget();
    const name = target.kind === 'file' ? target.name : undefined;
    get('save-location').hidden = locked || !this.session;
    get('save-target').textContent = target.kind === 'app' ? t('保存到当前应用') :
      target.kind === 'download' ? t('下载副本') : t('保存到文件');
    get('save-detail').textContent = target.kind === 'app' ? t('由当前应用接收文稿') :
      target.kind === 'download' ? t('此浏览器保存时会下载副本') : name ?? t('首次保存时选择文件位置');
    button('save-elsewhere').hidden = !name;
    button('save-elsewhere').disabled = locked || !this.session || this.busy;
    const saved = this.lastSave && !this.session?.dirty;
    status.textContent = locked || !this.session ? t('只读浏览') : this.busy ? t('正在保存…')
      : saved ? t('已保存')
      : state === 'saved' && this.session.dirty ? t('草稿已存 · 文件未保存')
      : state === 'failed' || state === 'saving' ? summary
      : this.session.dirty ? t('有未保存的更改') : t('可编辑');
    status.title = locked ? '' : saved && name ? t('已保存到 {0}', name) : draft?.error || (draft?.upToDate && this.session?.dirty ? t('仅保存在此浏览器，未修改原文件。') : '');
    button('file-save-pptx').disabled = locked || !this.session || this.busy;
    button('file-new').disabled = locked || this.busy;
    button('file-open').disabled = this.busy;
    button('file-drafts').disabled = this.busy;
    button('file-save').disabled = locked || !draft || state === 'saving';
    button('save-copy').disabled = locked || !this.session || this.busy;
    input('save-name').disabled = locked || !this.session;
    for (const b of this.menu.querySelectorAll<HTMLButtonElement>('[data-export]')) {
      b.disabled = this.exporting || !this.host.deck();
    }
    if (!this.exporting && !get('file-actions').hidden) this.message(draft?.error);
  }

  private async export(kind: ExportKind) {
    const deck = this.host.deck();
    if (!deck || this.exporting) return;
    const name = exportName(this.filename);
    const page = this.host.page();
    const include = input('include-hidden').checked;
    this.exporting = true;
    this.update();
    try {
      const blob = await exportSlides(deck, page, kind, include, message => this.message(message));
      downloadBlob(blob, name + (kind === 'png' ? t('-第{0}页', page + 1) : '') + '.' + kind);
      this.menu.hidePopover();
    } catch (err) {
      this.host.error(err instanceof Error ? err.message : t('导出失败。'));
      this.menu.hidePopover();
    } finally {
      this.exporting = false;
      this.update();
    }
  }

  private showDrafts(show: boolean) {
    button('file-current').setAttribute('aria-pressed', String(!show));
    button('file-drafts').setAttribute('aria-pressed', String(show));
    get('file-actions').hidden = show;
    get('draft-view').hidden = !show;
    this.message();
    this.update();
    if (show) void this.list();
  }

  private async openDraft(info: DraftInfo, download = false) {
    try {
      const draft = await readDraft(info.id);
      if (!draft) throw new Error(t('该草稿已不存在。'));
      this.menu.hidePopover();
      if (download) downloadBlob(draft.blob, draft.info.name);
      else this.host.restore(draft);
    } catch (err) {
      this.host.error(err instanceof Error ? err.message : t('读取草稿失败。'));
    }
  }

  private async list() {
    const list = get('draft-list');
    list.textContent = t('正在读取…');
    try {
      await this.flush();
      const drafts = await listDrafts();
      list.replaceChildren();
      if (!drafts.length) list.textContent = t('暂无本地草稿');
      for (const info of drafts) {
        const row = document.createElement('article');
        const title = document.createElement('strong');
        title.textContent = info.name + (this.draft?.info?.id === info.id ? t('（当前）') : '');
        const details = document.createElement('small');
        details.textContent = new Date(info.modified).toLocaleString(document.documentElement.lang) + ' · ' + info.count + t(' 张 · ') + Math.ceil(info.size / 1024) + ' KB';
        row.append(title, details);
        const action = (text: string, click: () => void) => {
          const b = document.createElement('button');
          b.type = 'button';
          b.textContent = text;
          b.onclick = click;
          row.append(b);
        };
        action(t('恢复'), () => { void this.openDraft(info); });
        action(t('下载'), () => { void this.openDraft(info, true); });
        action(t('删除'), async () => {
          if (!window.confirm(t('确定删除「{0}」的本地草稿吗？此操作无法撤销。', info.name))) return;
          try {
            if (!await deleteDraft(info)) this.message(t('草稿已变更，请核对后再删除。'));
            else {
              this.channel?.postMessage({ id: info.id, revision: info.revision });
              if (this.draft?.info?.id === info.id) this.draft.forget();
              try { if (sessionStorage.getItem(recent) === info.id) this.dismiss(); } catch { /* Optional hint. */ }
            }
            await this.list();
          } catch { this.message(t('删除草稿失败。')); }
        });
        list.append(row);
      }
    } catch {
      list.textContent = t('无法读取本地草稿，请检查浏览器的站点存储权限。');
    }
  }
}
