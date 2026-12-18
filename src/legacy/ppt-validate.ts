import { cssToHex } from '../font-colors';
import { PptValidationError } from '../save';
import type { ChartStore } from './ppt-chart-write';
import type { LinkChanges } from './ppt-links';
import { chartReferences, checkAnimation, checkChart, checkDeletedActions, checkLinks, checkTables, imageChecks } from './ppt-validate-refs';
import { t } from '../i18n';
import type { TableObject } from '../table-edit';
import type { TextBody } from '../model';
import { CompoundFile } from './compound-file';
import { getFonts, notesBody, slideReferences } from './ppt';
import { cropKeys, drawingRecords, getText, gradientStops, masterShapes, Property as P, textDirection } from './ppt-drawing';
import { maskedSource } from './ppt-picture';
import type { DrawingWriter } from './ppt-drawing-write';
import { field, liveDocument, records, RecordType as R } from './ppt-records';
import { paragraphsOf } from './ppt-text';
import { OutlineStyles } from './ppt-text-tags';

export interface PageCheck {
  persist: number;
  slideId?: number;
  hidden: boolean;
  notes?: string;
  shapes?: DrawingWriter['checks'];
  animationTargets?: number[];
  remapped?: ReadonlySet<number>;
}

function matchesText(expected: TextBody, actual: TextBody['paragraphs']) {
  return expected.paragraphs.length === actual.length && expected.paragraphs.every((p, i) => {
    const read = actual[i];
    if (p.list?.kind === 'number' && p.bullet?.text !== read.bullet?.text) return false;
    const runs = p.runs.filter(r => r.text.length);
    return runs.length === read.runs.length && runs.every(({ text, style }, j) => {
      const saved = read.runs[j];
      return saved.text === text && !!style.strike === !!saved.style.strike &&
        (style.spacing ?? 0) === (saved.style.spacing ?? 0) &&
        (style.caps ?? 'none') === (saved.style.caps ?? 'none') && style.kerning === saved.style.kerning &&
        Math.abs(style.size - saved.style.size) < 1e-6 &&
        cssToHex(style.highlight ?? undefined) === cssToHex(saved.style.highlight ?? undefined);
    });
  });
}

// Inspect the actual rebuilt compound file before handing it to the file
// picker, download or host. Do not decode bitmap data or activate OLE objects.
export function validatePpt(data: ArrayBuffer, expected: PageCheck[],
  resources: { links?: LinkChanges; charts?: ChartStore['written'] } = {}) {
  let part = '';
  let page = 0;
  try {
    const file = new CompoundFile(data);
    const { document, lookup } = liveDocument(file.read('PowerPoint Document')!, file.read('Current User')!);
    const atoms = records(document);
    const list = (instance: number) => atoms.find(r => r.type === R.SlideList && r.instance === instance);
    const imageUid = imageChecks(atoms, file);
    const refs = resources.charts?.size ? chartReferences(document) : new Map<number, number>();
    if (resources.links) {
      part = t('超链接');
      checkLinks(document, resources.links);
      part = '';
    }
    const slides = list(0)!;
    const slideIds = records(slides).filter(r => r.type === R.SlidePersist).map(r => field(r, 12));
    const pages = slideReferences(slides, new OutlineStyles(atoms));
    if (pages.length !== expected.length || !pages.length) throw new Error('PPT page count');
    const notes = new Map(records(list(2)).filter(r => r.type === R.SlidePersist).map(r => [field(r, 12), field(r, 0)]));
    const unsupported = () => { throw new Error('Invalid PPT text'); };
    const context = { fonts: getFonts(atoms), colors: [], styles: new Map(), onUnsupported: unsupported };
    for (const [i, { id, outlines }] of pages.entries()) {
      page = i + 1;
      part = '';
      const check = expected[i], slide = lookup(id);
      if (id !== check.persist || slide?.type !== R.Slide ||
        (check.slideId !== undefined && check.slideId !== slideIds[i])) throw new Error('PPT page reference');
      const children = records(slide);
      const show = children.find(r => r.type === R.SlideShowInfo);
      if (!!((show?.bytes[10] ?? 0) & 4) !== check.hidden) throw new Error('Hidden flag');
      if (resources.links?.deleted.size) {
        part = t('超链接');
        checkDeletedActions(slide, resources.links.deleted);
      }
      if (check.notes !== undefined) {
        part = t('演讲者备注');
        const noteId = field(children.find(r => r.type === R.SlideAtom), 16);
        const note = lookup(notes.get(noteId));
        const value = notesBody(drawingRecords(records(note))) ?? '';
        if (value !== check.notes.replace(/\r\n?/g, '\n')) throw new Error('PPT notes');
      }
      if (!check.shapes?.size && !check.animationTargets) continue;
      part = '';
      const drawing = drawingRecords(children);
      const shapes = masterShapes(drawing);
      if (check.animationTargets) {
        part = t('动画');
        checkAnimation(children, check.animationTargets, shapes, check.remapped ?? new Set());
      }
      if (!check.shapes?.size) continue;
      const tables = new Map<number, TableObject>();
      for (const [key, item] of check.shapes) if (item.table) tables.set(key, item.table);
      if (tables.size) {
        part = t('表格');
        checkTables(drawing, tables);
      }
      const ctx = { outlines, matchedOutlines: new Set<number>(), onUnsupported: unsupported };
      for (const [key, { text, fill, crop, mask, chartId, image }] of check.shapes) {
        part = chartId ? t('图表') : crop || image ? t('图片') : text ? t('文本框') : fill ? t('线性渐变') : t('表格');
        const shape = shapes.get(key);
        if (!shape) throw new Error('Missing PPT shape');
        if (chartId) checkChart(shape.children, chartId, refs, resources.charts, lookup);
        if (image) {
          if (shape.properties.get(image.key) !== image.index) throw new Error('Wrong PPT image reference');
          imageUid(image.index, image.uid);
        }
        if (crop && cropKeys.some((prop, i) =>
          ((shape.properties.get(prop) ?? 0) | 0) !== Math.round(crop[i] * 65536))) throw new Error('PPT crop mismatch');
        if (mask && (shape.type !== mask || !maskedSource(shape.children.find(c => c.type === R.ClientData),
          shape.properties.get(P.fillImage), imageUid))) throw new Error('PPT picture mask mismatch');
        if (text) {
          part = t('文本框');
          const source = getText(shape, ctx);
          if (!source || !matchesText(text, paragraphsOf(source, context))) throw new Error('PPT text mismatch');
          const body = source.layout?.body;
          if ((text.columns ?? 1) !== (body?.columns ?? 1) || (text.columnGap ?? 0) !== (body?.columnGap ?? 0)
            || !!text.rtlColumns !== !!body?.rtlColumns ||
            (text.direction ?? 'horz') !== (textDirection(shape.properties.get(P.textFlow)) ?? 'horz'))
            throw new Error('PPT text layout mismatch');
        }
        if (fill?.kind === 'linear') {
          part = t('线性渐变');
          const stops = gradientStops(shape, undefined, [], 1, 1);
          if (stops?.length !== fill.stops.length || stops.some((stop, j) =>
            cssToHex(stop.color) !== cssToHex(fill.stops[j].color) ||
            Math.abs(stop.offset - fill.stops[j].offset) > 1 / 65536)) throw new Error('PPT gradient mismatch');
        }
      }
    }
  } catch (cause) {
    const message = page
      ? part ? t('第 {0} 张幻灯片的{1}保存校验失败，未写入文件。请撤销最近的相关修改后重试。', page, part)
        : t('第 {0} 张幻灯片的保存校验失败，未写入文件。', page)
      : part ? t('PPT 超链接保存校验失败，未写入文件。请检查目标页后重试。') : t('PPT 保存校验失败，未写入文件。');
    throw new PptValidationError(message, { cause });
  }
}
