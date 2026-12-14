import { t } from '../i18n';
/*
 * Adapted from OwlOffice Word, src/io/doc/CompoundFile.ts.
 *
 * MIT License
 *
 * Copyright (c) 2026 张劲涛
 *
 * Permission is hereby granted, free of charge, to any person obtaining a copy
 * of this software and associated documentation files (the "Software"), to deal
 * in the Software without restriction, including without limitation the rights
 * to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
 * copies of the Software, and to permit persons to whom the Software is
 * furnished to do so, subject to the following conditions:
 *
 * The above copyright notice and this permission notice shall be included in all
 * copies or substantial portions of the Software.
 *
 * THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
 * IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
 * FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
 * AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
 * LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
 * OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
 * SOFTWARE.
 */

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const FREE = 0xffffffff;
const END = 0xfffffffe;
const DIRECTORY_ENTRY_SIZE = 128;

export function isCompoundFile(data: ArrayBuffer): boolean {
  const bytes = new Uint8Array(data);
  return SIGNATURE.every((byte, index) => bytes[index] === byte);
}

export function binaryView(bytes: Uint8Array): DataView {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

interface DirectoryEntry {
  name: string;
  type: number;
  left: number;
  right: number;
  child: number;
  start: number;
  size: number;
}

/** Read-only Compound File Binary storage (MS-CFB). */
export class CompoundFile {
  private readonly sectorSize: number;
  private readonly sectorCount: number;
  private readonly fat: Uint32Array;
  private readonly entries = new Map<string, DirectoryEntry>();
  private readonly root: DirectoryEntry;
  private readonly miniFatStart: number;
  private readonly miniFatCount: number;
  private miniFat?: Uint32Array;
  private miniStream?: Uint8Array;

  constructor(private readonly data: ArrayBuffer) {
    if (data.byteLength < 512 || !isCompoundFile(data)) {
      throw new Error(t("不是有效的 OLE 复合文件"));
    }
    const header = new DataView(data, 0, 512);
    const version = header.getUint16(26, true);
    const sectorShift = header.getUint16(30, true);
    if (!((version === 3 && sectorShift === 9) || (version === 4 && sectorShift === 12))
      || header.getUint16(28, true) !== 0xfffe || header.getUint16(32, true) !== 6
      || header.getUint32(56, true) !== 4096) {
      throw new Error(t("不支持的 OLE 复合文件头"));
    }
    this.sectorSize = 2 ** sectorShift;
    this.sectorCount = Math.floor(data.byteLength / this.sectorSize) - 1;
    const wordsPerSector = this.sectorSize / 4;
    const fatCount = header.getUint32(44, true);
    const difatCount = header.getUint32(72, true);
    if (fatCount === 0 || fatCount > this.sectorCount || difatCount > this.sectorCount
      || fatCount * wordsPerSector < this.sectorCount) {
      throw new Error(t("OLE 扇区分配表无效"));
    }
    const fatSectors = new Set<number>();
    const addFatSector = (id: number): void => {
      if (id === FREE) return;
      if (id >= this.sectorCount || fatSectors.has(id) || fatSectors.size === fatCount) {
        throw new Error(t("OLE 扇区分配表无效"));
      }
      fatSectors.add(id);
    };
    for (let at = 76; at < 512; at += 4) addFatSector(header.getUint32(at, true));
    let nextDifat = header.getUint32(68, true);
    const difatSectors = new Set<number>();
    for (let i = 0; i < difatCount; i++) {
      if (difatSectors.has(nextDifat)) throw new Error(t("OLE 双重分配表存在循环"));
      difatSectors.add(nextDifat);
      const sector = binaryView(this.sector(nextDifat));
      for (let at = 0; at < this.sectorSize - 4; at += 4) addFatSector(sector.getUint32(at, true));
      nextDifat = sector.getUint32(this.sectorSize - 4, true);
    }
    if (fatSectors.size !== fatCount || (difatCount !== 0 && nextDifat !== END)) {
      throw new Error(t("OLE 扇区分配表不完整"));
    }
    this.fat = new Uint32Array(this.sectorCount);
    let fatIndex = 0;
    for (const id of fatSectors) {
      const sector = binaryView(this.sector(id));
      for (let at = 0; at < this.sectorSize && fatIndex < this.fat.length; at += 4) {
        this.fat[fatIndex++] = sector.getUint32(at, true);
      }
    }

    const dirStart = header.getUint32(48, true);
    const dirSize = version === 4 ? header.getUint32(40, true) * this.sectorSize : undefined;
    const directory = this.readRegular(dirStart, dirSize);
    const view = binaryView(directory);
    const decoder = new TextDecoder("utf-16le", { ignoreBOM: true });
    const entryAt = (index: number): DirectoryEntry => {
      const at = index * DIRECTORY_ENTRY_SIZE;
      if (at + DIRECTORY_ENTRY_SIZE > view.byteLength) throw new Error(t("OLE 目录索引无效"));
      const nameLength = view.getUint16(at + 64, true);
      if (nameLength < 2 || nameLength > 64 || nameLength % 2 !== 0
        || view.getUint16(at + nameLength - 2, true) !== 0) throw new Error(t("OLE 目录项名称无效"));
      const highSize = version === 4 ? view.getUint32(at + 124, true) : 0;
      return {
        name: decoder.decode(directory.subarray(at, at + nameLength - 2)),
        type: view.getUint8(at + 66),
        left: view.getUint32(at + 68, true),
        right: view.getUint32(at + 72, true),
        child: view.getUint32(at + 76, true),
        start: view.getUint32(at + 116, true),
        size: highSize * 0x100000000 + view.getUint32(at + 120, true),
      };
    };
    this.root = entryAt(0);
    if (this.root.type !== 5) throw new Error(t("OLE 根目录无效"));
    const pending = [this.root.child];
    const seen = new Set<number>([0]);
    while (pending.length) {
      const index = pending.pop()!;
      if (index === FREE) continue;
      if (seen.has(index)) throw new Error(t("OLE 目录存在循环"));
      seen.add(index);
      const entry = entryAt(index);
      pending.push(entry.left, entry.right);
      if (entry.type === 2 || entry.type === 1) {
        const name = entry.name.toUpperCase();
        if (this.entries.has(name)) throw new Error(t("OLE 目录包含重复的流名称"));
        this.entries.set(name, entry);
      } else {
        throw new Error(t("OLE 目录项类型无效"));
      }
    }
    this.miniFatStart = header.getUint32(60, true);
    this.miniFatCount = header.getUint32(64, true);
  }

  has(name: string): boolean {
    return this.entries.has(name.toUpperCase());
  }

  read(name: string): Uint8Array | undefined {
    const entry = this.entries.get(name.toUpperCase());
    if (entry?.type !== 2) return undefined;
    if (entry.size === 0) return new Uint8Array();
    if (entry.size >= 4096) return this.readRegular(entry.start, entry.size);

    if (!this.miniFat || !this.miniStream) {
      const bytes = this.readRegular(this.miniFatStart, this.miniFatCount * this.sectorSize);
      const view = binaryView(bytes);
      this.miniStream = this.readRegular(this.root.start, this.root.size);
      this.miniFat = new Uint32Array(Math.min(bytes.length / 4, Math.floor(this.miniStream.length / 64)));
      for (let i = 0; i < this.miniFat.length; i++) this.miniFat[i] = view.getUint32(i * 4, true);
    }
    const chain = this.chain(entry.start, this.miniFat, Math.ceil(entry.size / 64));
    const output = new Uint8Array(entry.size);
    for (const [index, id] of chain.entries()) {
      const start = id * 64;
      output.set(this.miniStream.subarray(start, start + Math.min(64, output.length - index * 64)), index * 64);
    }
    return output;
  }

  private sector(id: number): Uint8Array {
    if (id >= this.sectorCount) throw new Error(t("OLE 扇区索引超出文件范围"));
    return new Uint8Array(this.data, (id + 1) * this.sectorSize, this.sectorSize);
  }

  private chain(start: number, fat: Uint32Array, expected?: number): number[] {
    if (expected !== undefined && expected > fat.length) throw new Error(t("OLE 数据流长度超出文件范围"));
    const chain: number[] = [];
    const seen = new Set<number>();
    let next = start;
    while (next !== END) {
      if (next >= fat.length || seen.has(next) || chain.length === expected) {
        throw new Error(t("OLE 扇区链无效或存在循环"));
      }
      seen.add(next);
      chain.push(next);
      next = fat[next];
    }
    if (expected !== undefined && chain.length !== expected) throw new Error(t("OLE 数据流不完整"));
    return chain;
  }

  private readRegular(start: number, size?: number): Uint8Array {
    if (size === 0) return new Uint8Array();
    const chain = this.chain(start, this.fat, size === undefined ? undefined : Math.ceil(size / this.sectorSize));
    const output = new Uint8Array(size ?? chain.length * this.sectorSize);
    for (const [index, id] of chain.entries()) {
      const at = index * this.sectorSize;
      output.set(this.sector(id).subarray(0, output.length - at), at);
    }
    return output;
  }
}
