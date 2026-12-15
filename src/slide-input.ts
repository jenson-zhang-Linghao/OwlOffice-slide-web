import { t } from './i18n';
import { isCompoundFile } from './legacy/compound-file';
import type { SlideInput } from './library';

// The host and embedded reader can belong to different windows. Avoid instanceof
// and copy only the specified view into the reader's realm for the ZIP decoder.
export async function inputBytes(input: SlideInput): Promise<ArrayBuffer> {
  if (ArrayBuffer.isView(input)) return new Uint8Array(input.buffer, input.byteOffset, input.byteLength).slice().buffer;
  const buffer = 'arrayBuffer' in input ? await input.arrayBuffer() : input;
  return new Uint8Array(buffer).slice().buffer;
}

export function presentationFormat(data: ArrayBuffer) {
  if (isCompoundFile(data)) return 'ppt';
  const bytes = new Uint8Array(data);
  if (bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4) return 'pptx';
  throw new Error(t('请选择 .ppt 或 .pptx 格式的 PowerPoint 文件。'));
}

export function presentationName(name: string, format: 'ppt' | 'pptx') {
  const base = name.trim() || t('未命名演示文稿.pptx');
  if (base.toLowerCase().endsWith('.' + format)) return base;
  return base.replace(/\.pptx?$/i, '') + '.' + format;
}
