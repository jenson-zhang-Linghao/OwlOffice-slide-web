// From OwlOffice Word (MIT). See public/owloffice-word-metafile-license.txt.
export type Point = [x: number, y: number];
export type Rect = [x: number, y: number, width: number, height: number];
export type Matrix = [number, number, number, number, number, number];

export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
export const COMPRESSED = 0x4000;
export const SOLID_COLOR = 0x8000;

export function multiply(a: Matrix, b: Matrix): Matrix {
  return [
    a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1],
    a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
    a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5],
  ];
}

export function formatNumbers(values: readonly number[]): string {
  return values.map((n) => Number(n.toFixed(5))).join(" ");
}

export function transform(matrix: Matrix): string {
  return `matrix(${formatNumbers(matrix)})`;
}

export function rectangle([x, y, width, height]: Rect): string {
  return `x="${x}" y="${y}" width="${width}" height="${height}"`;
}

export function color(argb: number): string {
  return "#" + ((argb << 8 | argb >>> 24) >>> 0).toString(16).padStart(8, "0");
}

export class EmfRecord {
  private readonly view: DataView;

  constructor(private readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  get size(): number { return this.bytes.length; }
  u8(at: number): number { return this.view.getUint8(at); }
  u16(at: number): number { return this.view.getUint16(at, true); }
  u32(at: number): number { return this.view.getUint32(at, true); }
  i32(at: number): number { return this.view.getInt32(at, true); }

  number(at: number): number {
    const value = this.view.getFloat32(at, true);
    if (!Number.isFinite(value) || Math.abs(value) > 1e7) throw new RangeError("Invalid EMF+ coordinate");
    return value;
  }

  has(at: number, length: number): boolean {
    return at >= 0 && length >= 0 && at <= this.size && length <= this.size - at;
  }

  slice(at: number, length: number): Uint8Array {
    if (!this.has(at, length)) throw new RangeError("Invalid EMF+ record length");
    return this.bytes.subarray(at, at + length);
  }

  subrecord(at: number, length = this.size - at): EmfRecord {
    return new EmfRecord(this.slice(at, length));
  }

  point(at: number, compressed = false): Point {
    return compressed
      ? [this.view.getInt16(at, true), this.view.getInt16(at + 2, true)]
      : [this.number(at), this.number(at + 4)];
  }

  rect(at: number, compressed = false): Rect {
    return [...this.point(at, compressed), ...this.point(at + (compressed ? 4 : 8), compressed)];
  }

  matrix(at: number): Matrix {
    return [0, 4, 8, 12, 16, 20].map((offset) => this.number(at + offset)) as Matrix;
  }

  text(at: number, length: number): string {
    return new TextDecoder("utf-16le", { ignoreBOM: true }).decode(this.slice(at, length * 2));
  }
}
