import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { openWorkbook } from '../../../src/index.js';
import { parseCalcChainPart } from '../../../src/parts/calc-chain/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function makeCalcChainPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/calcChain.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/calcChain.xml');
    if (part === undefined) {
        throw new Error('missing calcChain part');
    }
    return part;
}

function expectCalcChainError(xml: string, code: string): void {
    try {
        parseCalcChainPart(makeCalcChainPart(xml));
        expect.unreachable(`expected ${code} for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}

describe('parts/calc-chain (parseCalcChainPart & FWorkbook.parts.calcChain)', () => {
    it('faithfully parses <calcChain> entries (Transitional & Strict), omitted i/flags, and xmlDocument()', () => {
        const part = makeCalcChainPart(
            `<calcChain xmlns="${SPREADSHEET_NS}">
                <c r="b2" i="1" l="1" a="1"/>
                <c r="C3" s="1" t="0"/>
                <c ref="d4" i="2"/>
            </calcChain>`,
        );

        const parsed = parseCalcChainPart(part);
        expect(parsed.path).toBe('/xl/calcChain.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed.c).toEqual([
            { r: 'B2', ref: undefined, i: 1, s: undefined, l: true, t: undefined, a: true },
            {
                r: 'C3',
                ref: undefined,
                i: undefined,
                s: true,
                l: undefined,
                t: false,
                a: undefined,
            },
            {
                r: undefined,
                ref: 'D4',
                i: 2,
                s: undefined,
                l: undefined,
                t: undefined,
                a: undefined,
            },
        ]);

        const doc = parsed.xmlDocument();
        expect(doc.root.name).toBe('calcChain');
        expect(parsed.xmlDocument()).toBe(doc);

        const strictParsed = parseCalcChainPart(
            makeCalcChainPart(
                `<calcChain xmlns="${SPREADSHEET_STRICT_NS}"><c r="A1"/></calcChain>`,
            ),
        );
        expect(strictParsed.c).toEqual([
            {
                r: 'A1',
                ref: undefined,
                i: undefined,
                s: undefined,
                l: undefined,
                t: undefined,
                a: undefined,
            },
        ]);
    });

    it('rejects empty/malformed calcChain, Strict legacy ref, bad cell refs, and broken workbook relationships', () => {
        expectCalcChainError(`<notCalcChain xmlns="${SPREADSHEET_NS}"/>`, 'INVALID_CALC_CHAIN');
        expectCalcChainError(`<calcChain xmlns="${SPREADSHEET_NS}"/>`, 'INVALID_CALC_CHAIN');
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_NS}"><extLst/><c r="A1"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_NS}"><c i="1"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_NS}"><c r="A1" ref="B2"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_STRICT_NS}"><c xmlns="${SPREADSHEET_NS}" ref="A1"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_STRICT_NS}"><c i="1"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_STRICT_NS}"><c r="A1" ref="A1"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_NS}"><c r="A1:B2"/></calcChain>`,
            'INVALID_CELL_REF',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_NS}"><c ref="bad"/></calcChain>`,
            'INVALID_CELL_REF',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_NS}"><c r="A1" i="abc"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );
        expectCalcChainError(
            `<calcChain xmlns="${SPREADSHEET_NS}"><c r="A1" l="yes"/></calcChain>`,
            'INVALID_CALC_CHAIN',
        );

        const archive = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            '_rels/.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            ),
            'xl/workbook.xml': strToU8(
                `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/></workbook>`,
            ),
            'xl/_rels/workbook.xml.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/calcChain" Target="missing-calcChain.xml"/></Relationships>`,
            ),
        });
        const wb = openWorkbook(archive);
        try {
            wb.parts.calcChain();
            expect.unreachable('expected INVALID_CALC_CHAIN');
        } catch (err) {
            expect(err).toBeInstanceOf(XlsxError);
            expect((err as XlsxError).code).toBe('INVALID_CALC_CHAIN');
        }
    });
});
