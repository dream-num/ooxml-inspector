import { strFromU8, strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OpcError } from '../src/errors.js';
import { readZipEntries } from '../src/zip.js';

/**
 * 构造仅含 STORED 条目的最小合法 ZIP，用于精确测试重复条目或路径穿越等异常场景
 * （fflate.zipSync 以对象键入参，无法直接构造同名重复条目）。
 */
function buildRawStoredZip(
    files: ReadonlyArray<{ name: string; content: Uint8Array }>,
): Uint8Array {
    const localChunks: Uint8Array[] = [];
    const centralChunks: Uint8Array[] = [];
    let offset = 0;

    for (const file of files) {
        const nameBytes = strToU8(file.name);
        const content = file.content;

        const local = new Uint8Array(30 + nameBytes.length + content.length);
        const lv = new DataView(local.buffer);
        lv.setUint32(0, 0x04034b50, true);
        lv.setUint16(4, 20, true);
        lv.setUint16(8, 0, true); // STORED
        lv.setUint32(18, content.length, true);
        lv.setUint32(22, content.length, true);
        lv.setUint16(26, nameBytes.length, true);
        local.set(nameBytes, 30);
        local.set(content, 30 + nameBytes.length);
        localChunks.push(local);

        const central = new Uint8Array(46 + nameBytes.length);
        const cv = new DataView(central.buffer);
        cv.setUint32(0, 0x02014b50, true);
        cv.setUint16(4, 20, true);
        cv.setUint16(6, 20, true);
        cv.setUint16(10, 0, true); // STORED
        cv.setUint32(20, content.length, true);
        cv.setUint32(24, content.length, true);
        cv.setUint16(28, nameBytes.length, true);
        cv.setUint32(42, offset, true);
        central.set(nameBytes, 46);
        centralChunks.push(central);

        offset += local.length;
    }

    const cdOffset = offset;
    let cdSize = 0;
    for (const chunk of centralChunks) {
        cdSize += chunk.length;
    }

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, cdOffset, true);

    const total = new Uint8Array(cdOffset + cdSize + eocd.length);
    let cursor = 0;
    for (const chunk of [...localChunks, ...centralChunks, eocd]) {
        total.set(chunk, cursor);
        cursor += chunk.length;
    }
    return total;
}

describe('readZipEntries', () => {
    it('reads STORED and DEFLATE entries and skips directory placeholders', () => {
        const archive = zipSync({
            'xl/': new Uint8Array(0),
            '[Content_Types].xml': [strToU8('<Types/>'), { level: 0 }],
            'xl/workbook.xml': [
                strToU8('<workbook>hello world hello world</workbook>'),
                { level: 6 },
            ],
        });

        const entries = readZipEntries(archive);
        expect(entries).toHaveLength(2);

        const ct = entries[0];
        const wb = entries[1];
        expect(ct?.rawName).toBe('[Content_Types].xml');
        expect(ct?.normalizedPath).toBe('/[Content_Types].xml');
        expect(ct?.compressionMethod).toBe(0);
        expect(ct ? strFromU8(ct.bytes()) : '').toBe('<Types/>');

        expect(wb?.rawName).toBe('xl/workbook.xml');
        expect(wb?.normalizedPath).toBe('/xl/workbook.xml');
        expect(wb?.compressionMethod).toBe(8);
        expect(wb ? strFromU8(wb.bytes()) : '').toBe(
            '<workbook>hello world hello world</workbook>',
        );
    });

    it('rejects non-ZIP input and truncated ZIP archives', () => {
        expect(() => readZipEntries(new Uint8Array(0))).toThrowError(OpcError);
        try {
            readZipEntries(strToU8('not a zip file at all!'));
            expect.unreachable();
        } catch (err) {
            expect((err as OpcError).code).toBe('NOT_A_ZIP');
        }

        const valid = zipSync({ 'a.txt': strToU8('hello') });
        const truncated = valid.subarray(0, valid.length - 6);
        try {
            readZipEntries(truncated);
            expect.unreachable();
        } catch (err) {
            expect((err as OpcError).code).toBe('CORRUPT_ZIP');
        }
    });

    it('rejects path traversal entries', () => {
        const badZip = buildRawStoredZip([{ name: '../escape.xml', content: strToU8('<x/>') }]);
        try {
            readZipEntries(badZip);
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('INVALID_ZIP_PATH');
        }
    });

    it('rejects duplicate entries including ASCII case-insensitive duplicates', () => {
        const dupZip = buildRawStoredZip([
            { name: 'xl/workbook.xml', content: strToU8('<a/>') },
            { name: 'XL/Workbook.XML', content: strToU8('<b/>') },
        ]);

        try {
            readZipEntries(dupZip);
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('DUPLICATE_ZIP_ENTRY');
        }
    });

    it('enforces maxUncompressedBytes limit', () => {
        const archive = zipSync({
            'a.txt': strToU8('123456'),
            'b.txt': strToU8('123456'),
        });

        expect(readZipEntries(archive, { maxUncompressedBytes: 12 })).toHaveLength(2);

        try {
            readZipEntries(archive, { maxUncompressedBytes: 10 });
            expect.unreachable();
        } catch (err) {
            expect(err).toBeInstanceOf(OpcError);
            expect((err as OpcError).code).toBe('SIZE_LIMIT_EXCEEDED');
        }
    });
});
