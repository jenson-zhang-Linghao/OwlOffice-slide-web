import { t } from '../i18n';
import { readExcelChart } from './chart-excel';
import { updateGraph } from './chart-graph';
import { paintChart } from '../chart-render';
import type { Chart, SlideObject } from '../model';
import { chartPackage } from './chart-odf-write';
import { createStorage } from './compound-file';
import { atom, concat, container, longs, raw, replace } from './ppt-binary';
import { Property, shapeData } from './ppt-drawing';
import { embeddedObject, externalId, isExcelChart, readStorage, storageLimit } from './ppt-chart';
import { field, recordAt, records, RecordType as R, type PptRecord } from './ppt-records';

// LibreOffice.ChartDocument.1. Keep data in the embedded document and a
// separate preview for presentation software without that OLE server.
const classId = Uint8Array.of(0x7f, 0xa5, 0xd0, 0x0d, 0x3b, 0xcf, 0xd2, 0x4f,
  0xbd, 0xa4, 0x94, 0x42, 0x71, 0x9b, 0x2a, 0x73);

export async function chartStorage(chart: Chart) {
  const source = chart.excelSource ?? chart.graphSource;
  if (source) {
    const { storage, embed } = source;
    const file = await readStorage(recordAt(storage, 0));
    const stream = chart.excelSource ? 'Package' : 'Workbook';
    const workbook = file?.read(stream);
    if (!file || !workbook) throw new Error(t('无法保存此图表的数据。'));
    let patched: Uint8Array | undefined;
    if (chart.excelSource) {
      const excel = await readExcelChart(workbook, chart.frame, isExcelChart(recordAt(embed, 0)));
      patched = await excel?.update(chart);
    } else patched = updateGraph(workbook, chart);
    if (!patched) throw new Error(t('无法保存此图表的数据。'));
    if (patched === workbook) return storage;
    const bytes = file.replaceStreams(new Map([[stream, patched]]));
    if (bytes.byteLength > storageLimit) throw new Error(t('图表数据超出编辑范围。'));
    return packStorage(new Uint8Array(bytes));
  }
  const string = (s: string) => concat([longs(s.length + 1), new TextEncoder().encode(s + '\0')]);
  const compObj = concat([longs(0xfffe0001, 0xa03, 0xffffffff), classId, string('LibreOffice.ChartDocument.1'),
    string('Embedded Object'), longs(0)]);
  const { width, height } = chart.frame;
  const data = createStorage(classId, new Map<string, Uint8Array>([
    ['\x01Ole', longs(0x2000001, 0, 0, 0, 0)],
    ['\x01CompObj', compObj],
    ['\x02OlePres000', longs(0, 4, 1, -1, 0, 0, 0, 0, 0)],
    ['package_stream', await chartPackage(chart)],
    ['properties_stream', longs(0, width * 2540 / 96, 0, height * 2540 / 96)],
  ]));
  return packStorage(data);
}

async function packStorage(data: Uint8Array<ArrayBuffer>) {
  if (typeof CompressionStream === 'undefined') return atom(R.OleStorage, data);
  const stream = new Blob([data]).stream().pipeThrough(new CompressionStream('deflate'));
  const compressed = new Uint8Array(await new Response(stream).arrayBuffer());
  return atom(R.OleStorage, concat([longs(data.length), compressed]), 0, 1);
}

export function chartPreview(chart: Chart) {
  const canvas = document.createElement('canvas');
  const { width, height } = chart.frame;
  const scale = Math.min(2, 2048 / Math.max(1, width, height));
  canvas.width = Math.max(1, Math.ceil(width * scale));
  canvas.height = Math.max(1, Math.ceil(height * scale));
  const ctx = canvas.getContext('2d')!;
  ctx.scale(scale, scale);
  paintChart(ctx, chart);
  const png = atob(canvas.toDataURL('image/png').split(',')[1]);
  return { extension: 'png' as const, data: Uint8Array.from(png, c => c.charCodeAt(0)).buffer };
}

export class ChartStore {
  private readonly entries: PptRecord[];
  private readonly refs = new Map<number, number>();
  private readonly pending = new Map<number, { persist: number; chart: Chart }>();
  private readonly added: Uint8Array[] = [];
  private readonly removed = new Set<number>();
  readonly written = new Map<number, { persist: number; storage: Uint8Array }>();
  readonly removedPreviews = new Set<number>();
  private seed: number;

  constructor(list: PptRecord | undefined, private nextPersist: () => number,
    stream: Uint8Array, originals: SlideObject[], retained: SlideObject[]) {
    this.entries = records(list);
    this.seed = field(this.entries.find(e => e.type === R.ExternalSeed), 0) ?? 0;
    for (const entry of this.entries) {
      const ref = embeddedObject(entry);
      if (!ref) continue;
      this.refs.set(ref.id, ref.persist);
      this.seed = Math.max(this.seed, ref.id);
    }
    // Only prune objects positively identified as editable charts. Other OLE
    // objects, links and their storage streams stay opaque.
    const previews = new Map<number, number>();
    const visit = (object: SlideObject, removing: boolean) => {
      if (object.kind === 'group') for (const child of object.children) visit(child, removing);
      if (object.kind !== 'chart' || !object.origin || object.origin.copyPart !== undefined) return;
      const entry = recordAt(stream, Number(object.origin.path) - 8);
      const id = externalId(records(entry));
      if (id) {
        if (removing) {
          this.removed.add(id);
          const picture = shapeData(entry).properties.get(Property.image);
          if (picture) previews.set(id, picture);
        } else this.removed.delete(id);
      }
    };
    for (const obj of originals) visit(obj, true);
    for (const obj of retained) visit(obj, false);
    for (const [id, image] of previews) if (this.removed.has(id)) this.removedPreviews.add(image);
    for (const [id, image] of previews) if (!this.removed.has(id)) this.removedPreviews.delete(image);
  }

  bind(chart: Chart, existing?: number) {
    const persist = existing && this.refs.get(existing);
    if (persist && existing) {
      this.pending.set(existing, { persist, chart });
      return existing;
    }
    const id = ++this.seed;
    const next = this.nextPersist();
    this.pending.set(id, { persist: next, chart });
    const source = chart.excelSource ?? chart.graphSource;
    if (source) {
      // Duplicating a chart must retain its OLE class and ProgID.
      const embed = recordAt(source.embed, 0);
      const parts = records(embed).map(r => {
        if (r.type !== R.OleObject) return raw(r);
        const body = r.bytes.slice();
        body.set(longs(id), 8);
        body.set(longs(next), 16);
        return replace(r, body);
      });
      this.added.push(replace(embed, concat(parts)));
      return id;
    }
    this.added.push(container(R.OleEmbed, [
      atom(R.OleEmbedAtom, longs(0, 1)),
      atom(R.OleObject, longs(1, 0, id, 0, next, 0), 1),
    ]));
    return id;
  }

  async finish(objects: Map<number, Uint8Array>) {
    for (const [id, { persist, chart }] of this.pending) {
      const storage = await chartStorage(chart);
      objects.set(persist, storage);
      this.written.set(id, { persist, storage });
    }
    if (!this.added.length && !this.removed.size) return;
    const kept: Uint8Array[] = [];
    for (const entry of this.entries) {
      if (entry.type === R.ExternalSeed) continue;
      const ref = embeddedObject(entry);
      if (ref && this.removed.has(ref.id)) {
        objects.delete(ref.persist);
        continue;
      }
      kept.push(raw(entry));
    }
    return container(R.ExternalList, [atom(R.ExternalSeed, longs(this.seed)), ...kept, ...this.added]);
  }
}
