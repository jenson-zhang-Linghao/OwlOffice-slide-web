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
