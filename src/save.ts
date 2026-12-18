import { t } from './i18n';
import type { EditablePresentation, EditSession } from './edit-session';

export class PptValidationError extends Error {}

export const pptMime = 'application/vnd.ms-powerpoint';
export const pptxMime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

export async function writePresentation(document: EditablePresentation, source: EditSession['source']) {
  if (source.legacy) return (await import('./legacy/ppt-write')).writePpt(document, source);
  return (await import('./pptx-write')).writePptx(document, source);
}

type FilePicker = (options: {
  suggestedName: string;
  types: { description: string; accept: Record<string, string[]> }[];
  excludeAcceptAllOption: boolean;
}) => Promise<FileSystemFileHandle>;

export function browserPicker(): FilePicker | undefined {
  const picker = (window as Window & { showSaveFilePicker?: FilePicker }).showSaveFilePicker;
  return picker?.bind(window);
}

interface Destination {
  handle: FileSystemFileHandle;
  size: number;
  lastModified: number;
}

async function inspect(handle: FileSystemFileHandle): Promise<Destination> {
  const { size, lastModified } = await handle.getFile();
  return { handle, size, lastModified };
}

// A destination belongs to one open presentation, never to a file name or a draft.
export class PptxDestination {
  private current?: Destination;

  get name() { return this.current?.handle.name; }

  // Keep the current destination until the replacement has committed.
  async writeAs(name: string, makeFile: () => Promise<File>, pick: FilePicker) {
    const next = new PptxDestination();
    if (!await next.write(name, makeFile, pick)) return false;
    this.current = next.current;
    return true;
  }

  async write(name: string, makeFile: () => Promise<File>, pick: FilePicker) {
    const legacy = /\.ppt$/i.test(name);
    const extension = legacy ? '.ppt' : '.pptx';
    let target = this.current;
    if (!target) {
      let handle: FileSystemFileHandle;
      try {
        // Show the dialog while the click or shortcut still has user activation.
        handle = await pick({
          suggestedName: name,
          types: [{ description: 'PowerPoint', accept: { [legacy ? pptMime : pptxMime]: [extension] } }],
          excludeAcceptAllOption: true,
        });
      } catch (error) {
        if ((error as Error)?.name === 'AbortError') return false;
        throw error;
      }
      if (!handle.name.toLowerCase().endsWith(extension)) {
        throw new Error(legacy ? t('请选择 .ppt 文件作为保存目标。') : t('请选择 .pptx 文件作为保存目标。'));
      }
      target = await inspect(handle);
    }

    const file = await makeFile();
    // A failed disk write or revoked access requires a fresh picker on retry.
    this.current = undefined;
    const latest = await inspect(target.handle);
    if (target.size !== latest.size || target.lastModified !== latest.lastModified) {
      throw new Error(t('磁盘上的文件已更改，未覆盖。请重新保存并选择其他文件名。'));
    }
    const stream = await target.handle.createWritable();
    try {
      await stream.write(file);
      await stream.close();
    } catch (error) {
      await stream.abort().catch(() => {});
      throw error;
    }
    // The write is committed even if a subsequent metadata lookup fails.
    this.current = await inspect(target.handle).catch(() => undefined);
    return true;
  }
}
