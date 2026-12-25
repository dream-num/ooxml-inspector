import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import {
    formatCellRef,
    normalizeCellRef,
    parseCellRange,
    parseCellRef,
    parseSqref,
    parseWholeRowOrColumnRange,
    parseWorksheetSqref,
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
import { decodeXstring } from '../../src/common/text.js';
import {
    parseOutlineLevel,
    parsePositiveUnsignedInt,
    parseSignedInt,
    parseUnsignedInt,
    parseXmlDouble,
} from '../../src/common/xml-attr.js';
import { XlsxError } from '../../src/errors.js';
import { readRichText, richTextToPlainText } from '../../src/parts/shared/rich-text.js';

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

    it('streams faithful RichText runs, <rPr>, <rPh>, <phoneticPr>, and converts to plain text excluding <rPh>', () => {
        const streamed = readXml(
            `<si xmlns="${SPREADSHEET_NS}"><r><rPr><b/><i val="0"/><strike/><outline/><shadow/><condense/><extend val="0"/><u val="double"/><vertAlign val="superscript"/><sz val="11.5"/><color rgb="FFFF0000"/><rFont val="Arial_x0020_MT"/><family val="2"/><charset val="0"/><scheme val="minor"/></rPr><t>東京</t></r><r><t>_x0020_OK</t></r><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0" type="fullwidthKatakana" alignment="center"/></si>`,
            (r) => {
                r.readRoot();
                return readRichText(r, '/xl/sharedStrings.xml', 'INVALID_SHARED_STRINGS');
            },
        );
        expect(streamed).toEqual({
            t: undefined,
            r: [
                {
                    rPr: {
                        rFont: 'Arial MT',
                        charset: 0,
                        family: 2,
                        b: true,
                        i: false,
                        strike: true,
                        outline: true,
                        shadow: true,
                        condense: true,
                        extend: false,
                        color: {
                            auto: undefined,
                            indexed: undefined,
                            rgb: 'FFFF0000',
                            theme: undefined,
                            tint: undefined,
                        },
                        sz: 11.5,
                        u: 'double',
                        vertAlign: 'superscript',
                        scheme: 'minor',
                    },
                    t: '東京',
                },
                {
                    rPr: undefined,
                    t: ' OK',
                },
            ],
            rPh: [{ sb: 0, eb: 2, t: 'トウキョウ' }],
            phoneticPr: {
                fontId: 0,
                type: 'fullwidthKatakana',
                alignment: 'center',
            },
        });
        expect(richTextToPlainText(streamed)).toBe('東京 OK');
    });

    it('rejects malformed RichText structures (missing <r>/<t>, invalid order, bad <rPr> or <phoneticPr>)', () => {
        const badCases = [
            `<si xmlns="${SPREADSHEET_NS}"><r><rPr><b/></rPr></r></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><r><t>a</t><rPr><b/></rPr></r></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><r><rPr><sz val="bad"/></rPr><t>a</t></r></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><t>a</t><t>b</t></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><rPh sb="0"><t>x</t></rPh></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><t>ab</t><rPh sb="0" eb="1"/></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><t>東京</t><rPh sb="2" eb="1"><t>x</t></rPh></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><t>東京</t><rPh sb="0" eb="3"><t>x</t></rPh></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><t>x</t><phoneticPr fontId="0" type="bad"/></si>`,
            `<si xmlns="${SPREADSHEET_NS}"><r><t>a</t></r><t>late</t></si>`,
        ];
        for (const xml of badCases) {
            try {
                readXml(xml, (r) => {
                    r.readRoot();
                    return readRichText(r, '/xl/sharedStrings.xml', 'INVALID_SHARED_STRINGS');
                });
                expect.unreachable(`expected INVALID_SHARED_STRINGS for ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_SHARED_STRINGS');
            }
        }
        try {
            readXml(
                `<is xmlns="${SPREADSHEET_NS}"><r><rPr><color rgb="bad"/></rPr><t>x</t></r></is>`,
                (r) => {
                    r.readRoot();
                    return readRichText(r, '/xl/worksheets/sheet1.xml', 'INVALID_WORKSHEET', 'B3');
                },
            );
            expect.unreachable('expected INVALID_WORKSHEET with cellRef');
        } catch (err) {
            expect(err).toBeInstanceOf(XlsxError);
            expect((err as XlsxError).code).toBe('INVALID_WORKSHEET');
            expect((err as XlsxError).cellRef).toBe('B3');
        }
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

describe('整行和整列简写', () => {
    it.each([
        ['b:b', 'B1:B1048576'],
        ['A:C', 'A1:C1048576'],
        ['A:XFD', 'A1:XFD1048576'],
        ['3:5', 'A3:XFD5'],
        ['1:1048576', 'A1:XFD1048576'],
    ])('将 %s 展开为 %s', (raw, ref) => {
        expect(parseWholeRowOrColumnRange(raw)).toEqual(parseCellRange(ref));
        expect(parseSqref(raw)).toBeUndefined();
    });
    it.each([
        '',
        '  ',
        '0:1',
        '1:1048577',
        'A:XFE',
        '5:3',
        'C:A',
        'B',
        '3',
        '$B:$B',
        '01:02',
        'A:2',
        'A:B:C',
        'B:',
        'A1',
    ])('拒绝简写 %s', (raw) => {
        expect(parseWholeRowOrColumnRange(raw)).toBeUndefined();
    });
    it('区分显式区域与混合列表', () => {
        expect(parseWorksheetSqref('B1:B1048576')?.hadShorthand).toBe(false);
        expect(parseWorksheetSqref(' A1  B:B 3:5 ')).toEqual({
            hadShorthand: true,
            ranges: ['A1', 'B1:B1048576', 'A3:XFD5'].map(parseCellRange),
        });
        expect(parseWorksheetSqref('  ')).toBeUndefined();
        expect(parseWorksheetSqref('A1\u00a0B2')).toBeUndefined();
        expect(parseWorksheetSqref('B:B 5:3')).toBeUndefined();
    });
});
