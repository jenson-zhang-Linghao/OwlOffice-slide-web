import { t } from './i18n';
import JSZip from 'jszip';
import type { Presentation } from './model';
import { paintSlide } from './render';

export type ExportKind = 'pdf' | 'png' | 'zip';

export function exportName(name: string) {
  return name.trim().replace(/(?:\.pptx?)+$|\.(pdf|zip|png)$/i, '').replace(/[\\/:*?"<>|\u0000-\u001F]/g, '_')
    .trim().replace(/[. ]+$/, '') || t('演示文稿');
}

export function exportPages(deck: Presentation, page: number, kind: ExportKind, includeHidden: boolean) {
  if (kind === 'png') return [page];
  return deck.slides.flatMap((slide, i) => includeHidden || !slide.hidden ? [i] : []);
}

// PDF pages use the same painted pixels as the slideshow. Byte offsets include the
// compressed JPEG streams, so non-Latin labels don't depend on fonts in the PDF reader.
export function imagePdf(images: Blob[], pixels: { width: number; height: number }, deck: { width: number; height: number }) {
  const parts: BlobPart[] = [];
  const offsets: number[] = [];
  let bytes = 0;
  const append = (part: string | Blob) => {
    parts.push(part);
    bytes += typeof part === 'string' ? part.length : part.size;
  };
  const object = (content: string, stream?: Blob) => {
    offsets.push(bytes);
    append(`${offsets.length} 0 obj\n${content}\n`);
    if (stream) {
      append('stream\n');
      append(stream);
      append('\nendstream\n');
    }
    append('endobj\n');
  };
  const width = (deck.width * .75).toFixed(3), height = (deck.height * .75).toFixed(3);
  append('%PDF-1.4\n');
  object('<< /Type /Catalog /Pages 2 0 R >>');
  object(`<< /Type /Pages /Count ${images.length} /Kids [${images.map((_, i) => (3 + i * 3) + ' 0 R').join(' ')}] >>`);
  for (const [i, image] of images.entries()) {
    const id = 3 + i * 3;
    object(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Resources << /XObject << /Slide ${id + 1} 0 R >> >> /Contents ${id + 2} 0 R >>`);
    object(`<< /Type /XObject /Subtype /Image /Width ${pixels.width} /Height ${pixels.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${image.size} >>`, image);
    const content = new Blob([`q ${width} 0 0 ${height} 0 0 cm /Slide Do Q`]);
    object(`<< /Length ${content.size} >>`, content);
  }
  const start = bytes;
  append(`xref\n0 ${offsets.length + 1}\n0000000000 65535 f \n`);
  for (const offset of offsets) append(`${String(offset).padStart(10, '0')} 00000 n \n`);
  append(`trailer\n<< /Size ${offsets.length + 1} /Root 1 0 R >>\nstartxref\n${start}\n%%EOF\n`);
  return new Blob(parts, { type: 'application/pdf' });
}

export async function exportSlides(deck: Presentation, page: number, kind: ExportKind, includeHidden: boolean,
  progress: (value: string) => void) {
  const pages = exportPages(deck, page, kind, includeHidden);
  if (!pages.length) throw new Error(t('所有页面均已隐藏，请勾选「包含隐藏页」。'));
  const canvas = document.createElement('canvas');
  const ratio = 1920 / Math.max(deck.width, deck.height);
  const pdf: Blob[] = [];
  const zip = new JSZip();
  await document.fonts.ready;
  for (const [index, n] of pages.entries()) {
    progress(t("正在导出 {0} / {1}", index + 1, pages.length));
    paintSlide(canvas, deck, deck.slides[n], deck.width * ratio, deck.height * ratio, undefined, 1);
    const mime = kind === 'pdf' ? 'image/jpeg' : 'image/png';
    const blob = await new Promise<Blob>((resolve, reject) => canvas.toBlob(
      image => image?.type === mime ? resolve(image) : reject(new Error(t("第 {0} 张幻灯片导出失败。", n + 1))), mime, .95));
    if (kind === 'png') return blob;
    if (kind === 'pdf') pdf.push(blob);
    else zip.file(t("幻灯片-{0}.png", String(n + 1).padStart(3, '0')), blob);
  }
  return kind === 'pdf' ? imagePdf(pdf, canvas, deck) : zip.generateAsync({ type: 'blob', mimeType: 'application/zip' });
}
