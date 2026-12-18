import type JSZip from 'jszip';

// Stream only the requested ZIP members. Reject overlarge entries before
// allocating their full decompressed contents.
export async function member(zip: JSZip, path: string, max: number) {
  const item = zip.file(path);
  if (!item) return;
  interface Chunks {
    on(event: 'data', fn: (bytes: Uint8Array) => void): Chunks;
    on(event: 'error', fn: (error: Error) => void): Chunks;
    on(event: 'end', fn: () => void): Chunks;
    resume(): void;
    pause(): void;
  }
  const stream = (item as typeof item & { internalStream(type: 'uint8array'): Chunks }).internalStream('uint8array');
  return new Promise<string>((resolve, reject) => {
    const decoder = new TextDecoder();
    let length = 0, result = '';
    stream.on('data', bytes => {
      length += bytes.length;
      if (length > max) {
        stream.pause();
        reject(new RangeError('Embedded chart too large'));
      } else result += decoder.decode(bytes, { stream: true });
    }).on('error', reject).on('end', () => resolve(result + decoder.decode())).resume();
  });
}
