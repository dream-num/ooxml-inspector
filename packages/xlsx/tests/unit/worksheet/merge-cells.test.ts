import { XmlDocument } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseMergeCells } from '../../../src/features/worksheet/merge-cells.js';

describe('features/worksheet/merge-cells', () => {
    it('parses <mergeCells> in order regardless of omitted or mismatched count', () => {
        const mismatched = XmlDocument.parse(
            `<mergeCells xmlns="${SPREADSHEET_NS}" count="99">
                <mergeCell ref="a1:c1"/>
                <mergeCell ref="C3:D5"/>
            </mergeCells>`,
        );
        const merges = parseMergeCells(mismatched.root, '/xl/worksheets/sheet1.xml');
        expect(merges).toHaveLength(2);
        expect(merges[0]).toMatchObject({
            ref: 'A1:C1',
            startRow: 1,
            startCol: 1,
            endRow: 1,
            endCol: 3,
        });
        expect(merges[0]?.rawXml.name).toBe('mergeCell');
        expect(merges[1]).toMatchObject({
            ref: 'C3:D5',
            startRow: 3,
            startCol: 3,
            endRow: 5,
            endCol: 4,
        });

        const strictNoCount = XmlDocument.parse(
            `<x:mergeCells xmlns:x="${SPREADSHEET_STRICT_NS}"><x:mergeCell ref="B2:B4"/></x:mergeCells>`,
        );
        expect(
            parseMergeCells(strictNoCount.root, '/xl/worksheets/sheet1.xml').map((m) => m.ref),
        ).toEqual(['B2:B4']);
    });

    it('throws INVALID_CELL_REF on missing or inverted <mergeCell ref>', () => {
        for (const xml of [
            `<mergeCells xmlns="${SPREADSHEET_NS}"><mergeCell/></mergeCells>`,
            `<mergeCells xmlns="${SPREADSHEET_NS}"><mergeCell ref="C3:A1"/></mergeCells>`,
        ]) {
            try {
                parseMergeCells(XmlDocument.parse(xml).root, '/xl/worksheets/sheet1.xml');
                expect.unreachable('expected INVALID_CELL_REF');
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_CELL_REF');
            }
        }
    });
});
