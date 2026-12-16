import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import {
    formatCellRef,
    normalizeCellRef,
    parseCellRange,
    parseCellRef,
} from '../../src/common/cell-ref.js';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
    getRelTagAttr,
    isOfficeRelType,
    isSpreadsheetTag,
} from '../../src/common/namespace.js';
import { createLazyXmlDocument } from '../../src/common/part-base.js';
import { decodeXstring, readRichText } from '../../src/common/text.js';
import {
    parseOutlineLevel,
    parsePositiveUnsignedInt,
    parseSignedInt,
    parseUnsignedInt,
    parseXmlDouble,
} from '../../src/common/xml-attr.js';

describe('common/cell-ref', () => {
    it('parses and formats 1-based A1 cell references', () => {
        expect(parseCellRef('A1')).toEqual({ ref: 'A1', row: 1, col: 1 });
        expect(parseCellRef('z10')).toEqual({ ref: 'Z10', row: 10, col: 26 });
        expect(parseCellRef('AA1')).toEqual({ ref: 'AA1', row: 1, col: 27 });
        expect(parseCellRef('XFD1048576')).toEqual({
            ref: 'XFD1048576',
            row: 1048576,
            col: 16384,
        });

        expect(formatCellRef(1, 1)).toBe('A1');
        expect(formatCellRef(10, 26)).toBe('Z10');
        expect(formatCellRef(1, 27)).toBe('AA1');
        expect(formatCellRef(1048576, 16384)).toBe('XFD1048576');
        expect(normalizeCellRef('ab42')).toBe('AB42');
    });

    it('rejects malformed cell references', () => {
        for (const bad of ['', 'A0', 'A01', '1A', '$A$1', 'A1:B2', ' A1', '123', 'ABC']) {
            expect(parseCellRef(bad)).toBeUndefined();
        }
    });

    it('parses valid ST_Ref cell ranges and rejects inverted or malformed ranges', () => {
        expect(parseCellRange('C4')).toEqual({
            ref: 'C4',
            startRow: 4,
            startCol: 3,
            endRow: 4,
            endCol: 3,
        });
        expect(parseCellRange('a1:c2')).toEqual({
            ref: 'A1:C2',
            startRow: 1,
            startCol: 1,
            endRow: 2,
            endCol: 3,
        });
        expect(parseCellRange('c4:c4')).toEqual({
            ref: 'C4:C4',
            startRow: 4,
            startCol: 3,
            endRow: 4,
            endCol: 3,
        });

        for (const bad of ['', 'A:A', '1:1', 'A1:B2:C3', 'C5:A1', 'C1:A1', 'A5:A1', 'A1:', ':B2']) {
            expect(parseCellRange(bad)).toBeUndefined();
        }
    });
});

describe('common/namespace', () => {
    it('matches Transitional and Strict SpreadsheetML tags and relationship attributes', () => {
        const relIds = [
            `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet r:id="rId1"/></sheets></workbook>`,
            `<x:workbook xmlns:x="${SPREADSHEET_STRICT_NS}" xmlns:rel="${OFFICE_REL_STRICT_NS}"><x:sheets><x:sheet rel:id="rId2"/></x:sheets></x:workbook>`,
        ].map((xml) =>
            readXml(xml, (r) => {
                expect(isSpreadsheetTag(r.readRoot(), 'workbook')).toBe(true);
                let found: string | undefined;
                r.readChildren((child) => {
                    if (isSpreadsheetTag(child, 'sheets')) {
                        r.readChildren((sheetTag) => {
                            if (isSpreadsheetTag(sheetTag, 'sheet')) {
                                found = getRelTagAttr(sheetTag, 'id');
                            }
                        });
                    }
                });
                return found;
            }),
        );

        expect(relIds).toEqual(['rId1', 'rId2']);
        expect(isOfficeRelType(`${OFFICE_REL_NS}/worksheet`, 'worksheet')).toBe(true);
        expect(isOfficeRelType(`${OFFICE_REL_STRICT_NS}/worksheet`, 'worksheet')).toBe(true);
        expect(isOfficeRelType(`${OFFICE_REL_NS}/chartsheet`, 'worksheet')).toBe(false);
    });
});

describe('common/text', () => {
    it('decodes ST_Xstring escapes in a single pass', () => {
        expect(decodeXstring('plain')).toBe('plain');
        expect(decodeXstring('line1_x000D_\nline2')).toBe('line1\r\nline2');
        expect(decodeXstring('literal_x005F_x000D_end')).toBe('literal_x000D_end');
    });

    it('streams plain and rich text while excluding <rPh> phonetic runs', () => {
        const streamed = readXml(
            `<si xmlns="${SPREADSHEET_NS}"><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0"/><r><t>_x0020_OK</t></r></si>`,
            (r) => {
                r.readRoot();
                return readRichText(r);
            },
        );
        expect(streamed).toBe('東京 OK');
    });
});

describe('common/xml-attr & part-base', () => {
    it('validates strict xsd:unsignedInt, xsd:int, outlineLevel, and xsd:double lexical bounds', () => {
        expect(parseUnsignedInt('0')).toBe(0);
        expect(parseUnsignedInt('01')).toBe(1);
        expect(parseUnsignedInt(' +42 ')).toBe(42);
        expect(parseUnsignedInt('4294967295')).toBe(4294967295);
        expect(parseUnsignedInt('4294967296')).toBeUndefined();
        expect(parseUnsignedInt('-1')).toBeUndefined();

        expect(parsePositiveUnsignedInt('1')).toBe(1);
        expect(parsePositiveUnsignedInt('01')).toBe(1);
        expect(parsePositiveUnsignedInt('+2')).toBe(2);
        expect(parsePositiveUnsignedInt('4294967295')).toBe(4294967295);
        expect(parsePositiveUnsignedInt('0')).toBeUndefined();
        expect(parsePositiveUnsignedInt('4294967296')).toBeUndefined();

        expect(parseSignedInt('-2147483648')).toBe(-2147483648);
        expect(parseSignedInt('2147483647')).toBe(2147483647);
        expect(parseSignedInt('-0')).toBe(0);
        expect(parseSignedInt('2147483648')).toBeUndefined();
        expect(parseSignedInt('-2147483649')).toBeUndefined();

        expect(parseOutlineLevel('0')).toBe(0);
        expect(parseOutlineLevel('7')).toBe(7);
        expect(parseOutlineLevel('8')).toBeUndefined();

        expect(parseXmlDouble('12.5')).toBe(12.5);
        expect(parseXmlDouble('-.5e+2')).toBe(-50);
        expect(parseXmlDouble('0x1')).toBeUndefined();
        expect(parseXmlDouble('0b1')).toBeUndefined();
        expect(parseXmlDouble('Infinity')).toBeUndefined();
    });

    it('isolates createLazyXmlDocument snapshot from external byte mutation and caches parsed document', () => {
        const bytes = new TextEncoder().encode('<root a="1"/>');
        const getXmlDoc = createLazyXmlDocument(bytes);
        bytes.fill(0);

        const doc = getXmlDoc();
        expect(doc.root.name).toBe('root');
        expect(doc.root.attr('a')).toBe('1');
        expect(getXmlDoc()).toBe(doc);
    });
});
