import { t } from '../i18n';
import type { Presentation, Slide } from '../model';
import { CompoundFile, binaryView } from './compound-file';
import { drawLegacyPage, drawingRecords, geometry, LegacyImages, masterShapes, rgb, type DrawingContext } from './ppt-drawing';
import { field, liveDocument, masterToPx, RecordType, records, utf16, type PptRecord } from './ppt-records';
import { chartReader } from './ppt-chart';
import { OutlineStyles } from './ppt-text-tags';
import { legacyText, masterTextStyles, type LegacyText } from './ppt-text';

interface SlideReference {
  id: number;
  outlines: LegacyText[];
}

export function slideReferences(list: PptRecord, styles: OutlineStyles) {
  const slides: SlideReference[] = [];
  let body: PptRecord[] = [];
  let current: SlideReference | undefined, slideId = 0;
  const collectText = () => {
    if (current && body.length) current.outlines.push({ ...legacyText(body), style9: styles.get(slideId, current.outlines.length) });
    body = [];
  };
  for (const record of records(list)) {
    if (record.type === RecordType.SlidePersist) {
      collectText();
      const id = field(record, 0);
      if (id === undefined) throw new Error(t('PPT 页目录不完整。'));
      slideId = field(record, 12) ?? 0;
      current = { id, outlines: [] };
      slides.push(current);
    } else if (record.type === RecordType.TextHeader) {
      collectText();
      body.push(record);
    } else if (body.length) body.push(record);
  }
  collectText();
  return slides;
}

// Notes are separate persisted pages. Only the body has text type 2;
// captions, page numbers and date fields must not leak into the notes.
export function notesBody(entries: PptRecord[], depth = 0): string | undefined {
  if (depth > 64) return;
  for (const entry of entries) {
    if (entry.type === RecordType.ShapeGroup) {
      const text = notesBody(records(entry), depth + 1);
      if (text) return text;
    } else if (entry.type === RecordType.ShapeContainer) {
      const box = records(entry).find(item => item.type === RecordType.ClientTextbox);
      const text = legacyText(records(box));
      if (text.kind === 2 && text.value) return text.value.replace(/\r\n?|\x0b/g, '\n');
    }
  }
}

function getColors(atoms: PptRecord[]) {
  const item = atoms.find((atom) => atom.type === RecordType.ColorScheme && atom.instance === 1)
    ?? atoms.find((atom) => atom.type === RecordType.ColorScheme);
  if (!item || item.bytes.length < 32) return;
  const view = binaryView(item.bytes);
  return Array.from({ length: 8 }, (_, index) => rgb(view.getUint32(index * 4, true)));
}

export function getFonts(atoms: PptRecord[]) {
  const environment = records(atoms.find((item) => item.type === RecordType.Environment));
  const fontAtoms = records(environment.find((item) => item.type === RecordType.FontCollection));
  const fonts = new Map<number, string>();
  for (const atom of fontAtoms) {
    if (atom.type !== RecordType.FontEntity || atom.bytes.length < 64) continue;
    const name = utf16.decode(atom.bytes.subarray(0, 64)).split('\0')[0];
    if (name) fonts.set(atom.instance, name);
  }
  return fonts;
}

export async function readPpt(data: ArrayBuffer): Promise<Presentation> {
  return (await readPptDocument(data)).presentation;
}

export async function readPptDocument(data: ArrayBuffer): Promise<{ presentation: Presentation; source: import('../pptx').PptxSource }> {
  try {
    const container = new CompoundFile(data);
    if (container.has('EncryptedPackage')) throw new Error(t('暂不支持受密码保护的 PowerPoint 文件。'));
    const stream = container.read('PowerPoint Document');
    const current = container.read('Current User');
    if (!stream?.length || !current?.length) throw new Error(t('文件中没有 PowerPoint 97–2003 演示文稿。'));
    const { document, lookup } = liveDocument(stream, current);
    const atoms = records(document);
    const size = atoms.find((atom) => atom.type === RecordType.DocumentAtom);
    const width = masterToPx((field(size, 0) ?? 0) | 0);
    const height = masterToPx((field(size, 4) ?? 0) | 0);
    if (width <= 0 || height <= 0) throw new Error(t('PPT 幻灯片尺寸无效。'));
    const list = atoms.find((atom) => atom.type === RecordType.SlideList && atom.instance === 0);
    const references = list && slideReferences(list, new OutlineStyles(atoms));
    if (!references?.length) throw new Error(t('这份 PPT 演示文稿没有幻灯片。'));
    const masters = new Map<number, { atoms: PptRecord[]; drawing: PptRecord[] }>();
    const masterList = records(atoms.find((atom) => atom.type === RecordType.SlideList && atom.instance === 1));
    for (const entry of masterList.filter((atom) => atom.type === RecordType.SlidePersist)) {
      const id = field(entry, 12);
      const master = lookup(field(entry, 0));
      if (id !== undefined && (master?.type === RecordType.MainMaster || master?.type === RecordType.Slide)) {
        const masterAtoms = records(master);
        masters.set(id, { atoms: masterAtoms, drawing: drawingRecords(masterAtoms) });
      }
    }
    const notesPages = new Map<number, number>();
    const notesList = atoms.find(atom => atom.type === RecordType.SlideList && atom.instance === 2);
    for (const entry of records(notesList)) {
      if (entry.type !== RecordType.SlidePersist) continue;
      const notesId = field(entry, 12), persistId = field(entry, 0);
      if (notesId && persistId) notesPages.set(notesId, persistId);
    }
    const fonts = getFonts(atoms);
    const environment = records(atoms.find((item) => item.type === RecordType.Environment));
    const readChart = chartReader(atoms, lookup);
    const images = new LegacyImages(atoms, container.readView('Pictures'));
    const defaults = ['#ffffff', '#222222', '#777777', '#222222', '#4472c4', '#4472c4', '#ed7d31', '#a5a5a5'];
    const slides: Slide[] = await Promise.all(references.map(async ({ id, outlines }, index) => {
      const slide = lookup(id);
      if (slide?.type !== RecordType.Slide) throw new Error(t("PPT 的第 {0} 张幻灯片记录无效。", index + 1));
      const slideAtoms = records(slide);
      const definition = slideAtoms.find((atom) => atom.type === RecordType.SlideAtom);
      const show = slideAtoms.find(atom => atom.type === RecordType.SlideShowInfo);
      const hidden = Boolean((show?.bytes[10] ?? 0) & 4);
      const notesPage = lookup(notesPages.get(field(definition, 16) ?? 0));
      const notes = notesPage?.type === RecordType.Notes ? notesBody(drawingRecords(records(notesPage))) : undefined;
      const masterId = field(definition, 12);
      const master = masterId === undefined ? undefined : masters.get(masterId);
      const flags = definition && definition.bytes.length >= 22 ? binaryView(definition.bytes).getUint16(20, true) : 0;
      const inheritedColors = master && getColors(master.atoms);
      const colors = ((flags & 2) ? inheritedColors : getColors(slideAtoms)) ?? getColors(slideAtoms) ?? inheritedColors ?? defaults;
      let omitted = 0, approximated = 0;
      const ctx: DrawingContext = { fonts, colors, styles: new Map(), images, readChart, outlines, matchedOutlines: new Set(),
        master: masterShapes(master?.drawing ?? []), onApproximation: () => { approximated++; }, onUnsupported: () => { omitted++; } };
      ctx.styles = masterTextStyles([...environment, ...(master?.atoms ?? [])], ctx);
      const [base, page] = await Promise.all([
        drawLegacyPage(master?.drawing ?? [], { ...ctx, outlines: [] }, true),
        drawLegacyPage(drawingRecords(slideAtoms), ctx),
      ]);
      omitted += outlines.filter((text, index) => text.value && !ctx.matchedOutlines.has(index)).length;
      const outlineTitle = outlines.find((text) => (text.kind === 0 || text.kind === 6) && text.value)?.value.trim();
      return { hidden, notes, name: (ctx.title || outlineTitle || t("幻灯片 {0}", index + 1)).replace(/[\r\n\x0b]+/g, ' '),
        inheritedBackground: base.background ?? { kind: 'solid', color: colors[0] },
        background: (flags & 4 ? base.background ?? page.background : page.background) ?? { kind: 'solid', color: colors[0] },
        masterObjects: base.objects, hideMaster: !(flags & 1), customBackground: !(flags & 4),
        objects: page.objects, commentsLocked: true, omitted, approximated };
    }));
    return { presentation: { width, height, slides }, source: {
      legacy: { presets: new Set(geometry.values()) }, data, mainPart: 'PowerPoint Document', layouts: [], themeParts: [],
      slides: slides.map((original, index) => ({ original, part: String(references[index].id), relationship: '' })),
    } };
  } catch (error) {
    if (error instanceof RangeError) throw new Error(t('PPT 文件不完整或包含无效的二进制记录。'), { cause: error });
    throw error;
  }
}
