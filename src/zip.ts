// Reading the parts of a zip held in memory. The file is a stranger's, so the sizes it
// claims aren't relied on: a part is inflated only as far as its reader asks.
import { createInflateRaw } from 'zlib';

const END_RECORD = 0x06054b50;
const DIRECTORY_ENTRY = 0x02014b50;
const LOCAL_ENTRY = 0x04034b50;
/** How an OLE file starts: an .xls, or a workbook with a password. */
const OLE_FILE = 0xe011cfd0;

export interface ZipPart {
    text: string;
    /** False when the part goes on past the bytes asked for. */
    whole: boolean;
}

/** A part by its name, as text, up to `maxBytes` of it; undefined when the zip has none by that name. */
export type ZipReader = (name: string, maxBytes: number) => Promise<ZipPart | undefined>;

const damaged = (cause?: unknown): Error => new Error('The file is damaged, or is not a workbook.', {cause});

export function openZip(file: Buffer): ZipReader {
    // The directory's end record: 22 bytes, then a comment of up to 64 KB.
    let end = file.length - 22;
    const earliest = Math.max(0, end - 0xffff);
    while (end >= earliest && file.readUInt32LE(end) !== END_RECORD) end--;
    if (end < earliest) {
        if (file.length < 4 || file.readUInt32LE(0) !== OLE_FILE) throw damaged();
        throw new Error('The workbook is protected with a password, or is an .xls under another name.');
    }

    const entries = new Map<string, { method: number; start: number; size: number }>();
    let at = file.readUInt32LE(end + 16);
    for (let left = file.readUInt16LE(end + 10); left > 0; left--) {
        if (at + 46 > file.length || file.readUInt32LE(at) !== DIRECTORY_ENTRY) throw damaged();
        const nameEnd = at + 46 + file.readUInt16LE(at + 28);
        const local = file.readUInt32LE(at + 42);
        if (local + 30 <= file.length && file.readUInt32LE(local) === LOCAL_ENTRY) {
            // Part names are case-insensitive in a workbook.
            entries.set(file.toString('utf8', at + 46, nameEnd).toLowerCase(), {
                method: file.readUInt16LE(at + 10),
                start: local + 30 + file.readUInt16LE(local + 26) + file.readUInt16LE(local + 28),
                size: file.readUInt32LE(at + 20),
            });
        }
        at = nameEnd + file.readUInt16LE(at + 30) + file.readUInt16LE(at + 32);
    }

    return async (name, maxBytes) => {
        const entry = entries.get(name.toLowerCase());
        if (!entry) return undefined;
        const raw = file.subarray(entry.start, entry.start + entry.size);
        if (entry.method === 0) return {text: raw.toString('utf8', 0, maxBytes), whole: raw.length <= maxBytes};
        if (entry.method !== 8) throw damaged();
        const {bytes, whole} = await inflate(raw, maxBytes);
        return {text: bytes.toString('utf8'), whole};
    };
}

/** `raw` inflated, stopping once there are `maxBytes` of it. */
async function inflate(raw: Buffer, maxBytes: number): Promise<{ bytes: Buffer; whole: boolean }> {
    const inflater = createInflateRaw();
    inflater.end(raw);
    const chunks: Buffer[] = [];
    let size = 0;
    try {
        for await (const chunk of inflater as AsyncIterable<Buffer>) {
            chunks.push(chunk);
            size += chunk.length;
            if (size > maxBytes) break;
        }
    } catch (error) {
        throw damaged(error);
    }
    return {bytes: Buffer.concat(chunks).subarray(0, maxBytes), whole: size <= maxBytes};
}
