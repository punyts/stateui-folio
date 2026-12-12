import { fromUtf8, utf8 } from './utf8.js';

/** One file of a package: its path inside the archive and its bytes */
export interface ZipEntry {
    path: string;
    data: Uint8Array;
}

const CRC_TABLE = ((): Uint32Array => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        table[n] = c >>> 0;
    }
    return table;
})();

/** The CRC-32 of `data`, as ZIP stores it */
export function crc32(data: Uint8Array): number {
    let crc = 0xffffffff;
    for (const byte of data) crc = (CRC_TABLE[(crc ^ byte) & 0xff] as number) ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
}

/** The DOS date and time ZIP stores, fixed at 1 January 1980 so the same document always gives the same bytes */
const DOS_TIME = 0;
const DOS_DATE = (0 << 9) | (1 << 5) | 1;

/**
 * A ZIP archive of `entries`, each stored (method 0, not compressed), in the order given. Office packages accept stored
 * entries; leaving compression out keeps this free of any dependency and of Node and the DOM
 */
export function zip(entries: readonly ZipEntry[]): Uint8Array {
    const encoder = { encode: utf8 };
    const locals: Uint8Array[] = [];
    const centrals: Uint8Array[] = [];
    let offset = 0;
    for (const entry of entries) {
        const name = encoder.encode(entry.path);
        const crc = crc32(entry.data);
        const size = entry.data.length;
        const local = new Uint8Array(30 + name.length);
        const head = new DataView(local.buffer);
        head.setUint32(0, 0x04034b50, true);
        head.setUint16(4, 20, true);
        head.setUint16(6, 0x0800, true);
        head.setUint16(8, 0, true);
        head.setUint16(10, DOS_TIME, true);
        head.setUint16(12, DOS_DATE, true);
        head.setUint32(14, crc, true);
        head.setUint32(18, size, true);
        head.setUint32(22, size, true);
        head.setUint16(26, name.length, true);
        head.setUint16(28, 0, true);
        local.set(name, 30);
        locals.push(local, entry.data);

        const central = new Uint8Array(46 + name.length);
        const dir = new DataView(central.buffer);
        dir.setUint32(0, 0x02014b50, true);
        dir.setUint16(4, 20, true);
        dir.setUint16(6, 20, true);
        dir.setUint16(8, 0x0800, true);
        dir.setUint16(10, 0, true);
        dir.setUint16(12, DOS_TIME, true);
        dir.setUint16(14, DOS_DATE, true);
        dir.setUint32(16, crc, true);
        dir.setUint32(20, size, true);
        dir.setUint32(24, size, true);
        dir.setUint16(28, name.length, true);
        dir.setUint32(42, offset, true);
        central.set(name, 46);
        centrals.push(central);
        offset += local.length + size;
    }
    const centralSize = centrals.reduce((sum, part) => sum + part.length, 0);
    const end = new Uint8Array(22);
    const tail = new DataView(end.buffer);
    tail.setUint32(0, 0x06054b50, true);
    tail.setUint16(8, entries.length, true);
    tail.setUint16(10, entries.length, true);
    tail.setUint32(12, centralSize, true);
    tail.setUint32(16, offset, true);
    const parts = [...locals, ...centrals, end];
    const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
    let at = 0;
    for (const part of parts) {
        out.set(part, at);
        at += part.length;
    }
    return out;
}

/** The entries of an archive `zip` wrote (stored entries only), for tests and for reading a package back */
export function unzip(archive: Uint8Array): ZipEntry[] {
    const view = new DataView(archive.buffer, archive.byteOffset, archive.byteLength);
    const decoder = { decode: fromUtf8 };
    let endAt = archive.length - 22;
    while (endAt >= 0 && view.getUint32(endAt, true) !== 0x06054b50) endAt--;
    if (endAt < 0) throw new Error('unzip: no end of central directory');
    const count = view.getUint16(endAt + 10, true);
    let at = view.getUint32(endAt + 16, true);
    const entries: ZipEntry[] = [];
    for (let index = 0; index < count; index++) {
        const nameLength = view.getUint16(at + 28, true);
        const extra = view.getUint16(at + 30, true);
        const comment = view.getUint16(at + 32, true);
        const size = view.getUint32(at + 20, true);
        const local = view.getUint32(at + 42, true);
        const path = decoder.decode(archive.subarray(at + 46, at + 46 + nameLength));
        const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
        entries.push({ path, data: archive.slice(start, start + size) });
        at += 46 + nameLength + extra + comment;
    }
    return entries;
}
