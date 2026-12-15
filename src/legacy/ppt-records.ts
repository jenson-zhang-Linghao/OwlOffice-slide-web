import { t } from '../i18n';
import { binaryView } from './compound-file';

// MS-PPT record types, with the MS-ODRAW records embedded in slide drawings.
export const RecordType = {
  Document: 0x03e8, DocumentAtom: 0x03e9, Slide: 0x03ee, SlideAtom: 0x03ef,
  Notes: 0x03f0, SlideShowInfo: 0x03f9,
  Environment: 0x03f2, SlidePersist: 0x03f3, MainMaster: 0x03f8,
  DrawingGroup: 0x040b, Drawing: 0x040c, Placeholder: 0x0bc3,
  FontCollection: 0x07d5, ColorScheme: 0x07f0,
  OutlineTextRef: 0x0f9e, TextHeader: 0x0f9f, TextChars: 0x0fa0,
  StyleText: 0x0fa1, TextMasterStyle: 0x0fa3, TextBytes: 0x0fa8, FontEntity: 0x0fb7,
  SlideList: 0x0ff0, UserEdit: 0x0ff5, CurrentUser: 0x0ff6, PersistDirectory: 0x1772,
  DrawingGroupContainer: 0xf000, BlipStore: 0xf001, DrawingContainer: 0xf002,
  ShapeGroup: 0xf003, ShapeContainer: 0xf004, BlipStoreEntry: 0xf007,
  GroupBounds: 0xf009, Shape: 0xf00a, ShapeProperties: 0xf00b, ClientTextbox: 0xf00d,
  ChildAnchor: 0xf00f, ClientAnchor: 0xf010, ClientData: 0xf011,
} as const;

export interface PptRecord {
  type: number;
  instance: number;
  bytes: Uint8Array;
  end: number;
}

export function recordAt(data: Uint8Array, offset: number): PptRecord {
  if (!Number.isInteger(offset) || offset < 0 || offset > data.length - 8) {
    throw new RangeError(t('PPT 记录位置超出数据流范围。'));
  }
  const header = binaryView(data.subarray(offset, offset + 8));
  const end = offset + 8 + header.getUint32(4, true);
  if (end > data.length) throw new RangeError(t('PPT 记录长度超出数据流范围。'));
  return { type: header.getUint16(2, true), instance: header.getUint16(0, true) >>> 4,
    bytes: data.subarray(offset + 8, end), end };
}

export function records(parent: PptRecord | undefined): PptRecord[] {
  if (!parent) return [];
  const children: PptRecord[] = [];
  for (let offset = 0; offset < parent.bytes.length;) {
    const child = recordAt(parent.bytes, offset);
    children.push(child);
    offset = child.end;
  }
  return children;
}

export function field(record: PptRecord | undefined, offset: number) {
  return record && offset + 4 <= record.bytes.length ? binaryView(record.bytes).getUint32(offset, true) : undefined;
}

// A presentation master unit is 1/576 inch; the viewer uses 96 CSS pixels/inch.
export const masterToPx = (value: number) => value / 6;
export const utf16 = new TextDecoder('utf-16le', { ignoreBOM: true });

export function liveDocument(data: Uint8Array, current: Uint8Array) {
  const user = recordAt(current, 0);
  if (user.type !== RecordType.CurrentUser || user.bytes.length < 12) throw new Error(t('PPT 缺少有效的当前编辑记录。'));
  const token = field(user, 4);
  if (token === 0xf3d1c4df) throw new Error(t('暂不支持受密码保护的 PPT 文件。'));
  if (token !== 0xe391c05f) throw new Error(t('此文件不是受支持的 PowerPoint 97–2003 演示文稿。'));
  let offset = field(user, 8)!;
  const newest = recordAt(data, offset);
  const documentId = field(newest, 16);
  const offsets = new Map<number, number>();
  const seen = new Set<number>();
  for (;;) {
    if (seen.has(offset)) throw new Error(t('PPT 编辑记录链存在循环。'));
    seen.add(offset);
    const edit = recordAt(data, offset);
    if (edit.type !== RecordType.UserEdit || edit.bytes.length < 28) throw new Error(t('PPT 编辑记录无效。'));
    if (field(edit, 28)) throw new Error(t('暂不支持受密码保护的 PPT 文件。'));
    const directoryOffset = field(edit, 12)!;
    const directory = recordAt(data, directoryOffset);
    if (directory.type !== RecordType.PersistDirectory && directory.type !== 0x1771) {
      throw new Error(t('PPT 持久对象目录无效。'));
    }
    const view = binaryView(directory.bytes);
    for (let at = 0; at < view.byteLength;) {
      const entry = view.getUint32(at, true);
      const count = entry >>> 20;
      const id = entry & 0xfffff;
      at += 4;
      if (!count || count * 4 > view.byteLength - at) throw new Error(t('PPT 持久对象目录不完整。'));
      for (let index = 0; index < count; index++, at += 4) {
        if (!offsets.has(id + index)) offsets.set(id + index, view.getUint32(at, true));
      }
    }
    const previous = field(edit, 8)!;
    if (previous === 0) break;
    offset = previous;
  }
  const lookup = (id: number | undefined) => {
    const position = id === undefined ? undefined : offsets.get(id);
    return position === undefined ? undefined : recordAt(data, position);
  };
  const document = lookup(documentId);
  if (document?.type !== RecordType.Document) throw new Error(t('PPT 缺少演示文稿记录。'));
  return { document, lookup };
}
