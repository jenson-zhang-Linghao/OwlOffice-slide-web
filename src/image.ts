import { t } from './i18n';
import type { EmbeddedPicture } from './model';

export async function decodeImage(data: BlobPart, type: string): Promise<HTMLImageElement | undefined> {
  const url = URL.createObjectURL(new Blob([data], { type }));
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    return image;
  } catch {
    return undefined;
  } finally {
    URL.revokeObjectURL(url);
  }
}

export async function readPictureFile(file: File): Promise<{ image: HTMLImageElement; embedded: EmbeddedPicture }> {
  const data = await file.arrayBuffer();
  const bytes = new Uint8Array(data);
  const extension = [137, 80, 78, 71, 13, 10, 26, 10].every((byte, index) => bytes[index] === byte) ? 'png'
    : bytes[0] === 255 && bytes[1] === 216 && bytes[2] === 255 ? 'jpeg' : undefined;
  if (!extension) throw new Error(t('请选择 PNG 或 JPEG 图片。'));
  const image = await decodeImage(data, `image/${extension}`);
  if (!image?.naturalWidth || !image.naturalHeight) throw new Error(t('无法读取所选图片。'));
  return { image, embedded: { data, extension } };
}
