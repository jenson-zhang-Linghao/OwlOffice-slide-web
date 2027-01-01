import { t } from './i18n';
import { PptValidationError, writePresentation } from './save';
import type { EditSession, EditablePresentation } from './edit-session';

export interface DraftInfo {
  id: string;
  revision: string;
  name: string;
  modified: number;
  count: number;
  page: number;
  size: number;
}

export interface Draft {
  info: DraftInfo;
  blob: Blob;
}

const metadata = 'documents', files = 'files';

function openDatabase() {
  return new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open('owloffice-slide', 1);
    request.onupgradeneeded = () => {
      request.result.createObjectStore(metadata, { keyPath: 'id' });
      request.result.createObjectStore(files);
    };
    request.onblocked = () => reject(new Error(t('本地草稿库正被占用。')));
    request.onerror = () => reject(request.error);
    request.onsuccess = () => resolve(request.result);
  });
}

// Keep the file and its entry atomic. Listing drafts never reads the presentation payloads.
async function transaction<T>(mode: IDBTransactionMode,
  action: (entries: IDBObjectStore, data: IDBObjectStore, done: (value: T) => void, fail: (error: unknown) => void) => void) {
  const db = await openDatabase();
  try {
    return await new Promise<T>((resolve, reject) => {
      const tx = db.transaction([metadata, files], mode);
      let result: T;
      tx.oncomplete = () => resolve(result);
      tx.onabort = () => reject(tx.error ?? new Error(t('无法访问本地草稿。')));
      const fail = (error: unknown) => {
        // A synchronous failure while queuing the blob must roll back the metadata too.
        tx.abort();
        reject(error);
      };
      try {
        action(tx.objectStore(metadata), tx.objectStore(files), value => { result = value; }, fail);
      } catch (error) { fail(error); }
    });
  } finally {
    db.close();
  }
}

export function listDrafts() {
  return transaction<DraftInfo[]>('readonly', (entries, _, done) => {
    const request = entries.getAll();
    request.onsuccess = () => done(request.result.sort((a, b) => b.modified - a.modified));
  });
}

export function readDraft(id: string) {
  return transaction<Draft | undefined>('readonly', (entries, data, done) => {
    const info = entries.get(id);
    const file = data.get(id);
    file.onsuccess = () => done(info.result && file.result ? { info: info.result, blob: file.result } : undefined);
  });
}

export function deleteDraft(info: DraftInfo) {
  return transaction<boolean>('readwrite', (entries, data, done) => {
    const current = entries.get(info.id);
    current.onsuccess = () => {
      if (current.result?.revision !== info.revision) return done(false);
      entries.delete(info.id);
      data.delete(info.id);
      done(true);
    };
  });
}

function draftKey() {
  return Array.from(crypto.getRandomValues(new Uint8Array(16)), byte => byte.toString(16).padStart(2, '0')).join('');
}

export function draftInfo(previous: DraftInfo | undefined, stored: DraftInfo | undefined,
  details: Pick<DraftInfo, 'name' | 'page' | 'count' | 'size'>): DraftInfo {
  // Editing the same restored file in another tab must not overwrite that tab's changes.
  const id = previous && previous.revision === stored?.revision ? previous.id : draftKey();
  return { ...details, id, revision: draftKey(), modified: Date.now() };
}

function storeDraft(previous: DraftInfo | undefined, name: string, page: number, count: number, blob: Blob) {
  return transaction<DraftInfo>('readwrite', (entries, data, done, fail) => {
    const save = (stored?: DraftInfo) => {
      const info = draftInfo(previous, stored, { name, page, count, size: blob.size });
      entries.put(info);
      data.put(blob, info.id);
      done(info);
    };
    if (!previous) return save();
    const current = entries.get(previous.id);
    current.onsuccess = () => {
      try { save(current.result); } catch (error) { fail(error); }
    };
  });
}

export type DraftState = 'idle' | 'pending' | 'saving' | 'saved' | 'failed';
export type SaveDraft = (previous: DraftInfo | undefined, name: string, page: number,
  document: EditablePresentation, source: EditSession['source']) => Promise<DraftInfo>;

const saveDraft: SaveDraft = async (previous, name, page, document, source) => {
  const blob = await writePresentation(document, source);
  return storeDraft(previous, name, page, document.slides.length, blob);
};

export class DraftSession {
  private seen: EditablePresentation;
  private saved?: EditablePresentation;
  private timer?: ReturnType<typeof setTimeout>;
  private deadline?: number;
  private running?: Promise<void>;
  private page = 0;
  state: DraftState;
  error = '';

  constructor(private session: EditSession, public name: string, public info: DraftInfo | undefined,
    public enabled: boolean, private notify: () => void, private write: SaveDraft = saveDraft) {
    this.seen = session.document;
    this.state = info ? 'saved' : 'idle';
    if (info) this.saved = this.seen;
  }

  get upToDate() { return this.session.document === this.saved; }

  sync(page: number) {
    this.page = page;
    if (this.session.document === this.seen) return;
    this.seen = this.session.document;
    if (!this.enabled) {
      this.state = this.upToDate ? 'saved' : 'idle';
      return;
    }
    this.schedule();
  }

  setEnabled(enabled: boolean) {
    this.enabled = enabled;
    this.cancelTimer();
    this.error = '';
    if (enabled && !this.upToDate && (this.session.dirty || this.info)) this.schedule();
    else this.state = this.upToDate ? 'saved' : 'idle';
    this.notify();
  }

  private schedule() {
    this.state = 'pending';
    this.deadline ??= Date.now() + 12000;
    clearTimeout(this.timer);
    this.timer = setTimeout(() => { void this.flush(); }, Math.min(1600, this.deadline - Date.now()));
  }

  private cancelTimer() {
    clearTimeout(this.timer);
    this.timer = this.deadline = undefined;
  }

  async flush(force = false): Promise<void> {
    if (this.running) await this.running;
    if (!force && (!this.enabled || this.state !== 'pending')) return;
    if (this.running) return this.running;
    this.cancelTimer();
    if (this.upToDate && !force) {
      this.state = 'saved';
      this.notify();
      return;
    }
    const { document, source } = this.session;
    this.state = 'saving';
    this.error = '';
    this.notify();
    this.running = this.write(this.info, this.name, this.page, document, source).then(info => {
      this.info = info;
      this.saved = document;
      this.state = this.upToDate ? 'saved' : this.enabled ? 'pending' : 'idle';
    }).catch(error => {
      this.error = error instanceof PptValidationError ? error.message :
        error?.name === 'QuotaExceededError' ? t('浏览器存储空间不足，请下载文稿或清理旧草稿。') :
        t('本地草稿保存失败，请下载副本并检查浏览器存储权限。');
      // A newer edit may already be waiting for this write to finish.
      this.state = this.enabled && document !== this.session.document ? 'pending' : 'failed';
    }).finally(() => {
      this.running = undefined;
      this.notify();
    });
    return this.running;
  }

  // Another window changed this revision. Keep pending edits and let the next
  // write allocate a separate draft instead of claiming the old one is current.
  detach() {
    this.info = this.saved = undefined;
    if (this.state === 'saved') this.state = 'idle';
    this.notify();
  }

  forget() {
    this.cancelTimer();
    this.info = this.saved = undefined;
    this.state = 'idle';
    this.error = '';
    this.notify();
  }
}
