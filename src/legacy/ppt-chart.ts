import type { Chart, Frame } from '../model';
import { CompoundFile } from './compound-file';
import { field, RecordType as R, records, type PptRecord } from './ppt-records';
import { raw } from './ppt-binary';
import { readExcelChart } from './chart-excel';
import { readGraph } from './chart-graph';
import { readChartPackage } from './chart-odf';

export function externalId(children: PptRecord[]) {
  const data = children.find(item => item.type === R.ClientData);
  return field(records(data).find(item => item.type === R.ExternalRef), 0);
}

export function embeddedObject(entry: PptRecord) {
  if (entry.type !== R.OleEmbed) return;
  const obj = records(entry).find(item => item.type === R.OleObject);
  const id = field(obj, 8), persist = field(obj, 16);
  if (id && persist) return { id, persist };
}

export function isExcelChart(embed: PptRecord) {
  const progId = records(embed).find(r => r.type === 4026 && r.instance === 1);
  return !!progId && /^Excel\.Chart(?:\.\d+)?$/i.test(new TextDecoder('utf-16le').decode(progId.bytes).replace(/\0+$/, ''));
}

export const storageLimit = 16 * 1024 * 1024;
export async function readStorage(record: PptRecord) {
  if (record.type !== R.OleStorage || record.bytes.length > storageLimit) return;
  if (record.instance === 0) return new CompoundFile(record.bytes.slice().buffer);
  const size = field(record, 0);
  if (record.instance !== 1 || !size || size > storageLimit) return;
  const data = record.bytes.slice(4);
  let bytes: Uint8Array<ArrayBuffer> | undefined;
  try {
    bytes = await inflateStorage(new Blob([data]), size, 'deflate');
  } catch (error) {
    // PowerPoint for Mac writes some OLE payloads with Z_SYNC_FLUSH,
    // omitting the final block and checksum. Finish just this variant with
    // an empty final block. Still enforce the declared size and parse the CFB.
    if (data.length < 7 || data[0] !== 0x78 || data[1] !== 1 ||
      new DataView(data.buffer).getUint32(data.length - 4) !== 0xffff) throw error;
    bytes = await inflateStorage(new Blob([data.subarray(2), Uint8Array.of(3, 0)]), size, 'deflate-raw');
  }
  if (bytes) return new CompoundFile(bytes.buffer);
}

async function inflateStorage(blob: Blob, size: number, format: 'deflate' | 'deflate-raw') {
  const stream = blob.stream().pipeThrough(new DecompressionStream(format));
  const reader = stream.getReader();
  const bytes = new Uint8Array(size);
  let at = 0;
  for (;;) {
    const { value, done } = await reader.read();
    if (done) break;
    if (at + value.length > size) {
      await reader.cancel();
      return;
    }
    bytes.set(value, at);
    at += value.length;
  }
  if (at === size) return bytes;
}

export function chartReader(atoms: PptRecord[], lookup: (id: number) => PptRecord | undefined) {
  const items = new Map<number, { persist: number; embed: PptRecord }>();
  for (const entry of records(atoms.find(item => item.type === R.ExternalList))) {
    const ref = embeddedObject(entry);
    if (ref) items.set(ref.id, { persist: ref.persist, embed: entry });
  }
  const cache = new Map<number, Promise<Chart | undefined>>();
  async function read(persist: number, embed: PptRecord, frame: Frame) {
    const entry = lookup(persist);
    const file = entry && await readStorage(entry);
    const data = file?.read('package_stream');
    if (data) return readChartPackage(data, frame);
    const packageData = file?.read('Package');
    if (packageData && entry) {
      const excel = await readExcelChart(packageData, frame, isExcelChart(embed));
      if (excel) return { ...excel.chart, excelSource: {
        storage: raw(entry).slice(), embed: raw(embed).slice(), locked: excel.locked,
      } };
      return;
    }
    const workbook = file?.read('Workbook');
    const graph = workbook && readGraph(workbook, frame);
    if (graph && entry) return { ...graph, graphSource: { storage: raw(entry).slice(), embed: raw(embed).slice() } };
  }
  return async (id: number, frame: Frame) => {
    const item = items.get(id);
    if (!item) return;
    const { persist, embed } = item;
    // Corrupt, linked or unsupported objects can still have a cached preview.
    if (!cache.has(persist)) cache.set(persist, read(persist, embed, frame).catch(() => undefined));
    const chart = await cache.get(persist);
    return chart && { ...chart, frame };
  };
}
