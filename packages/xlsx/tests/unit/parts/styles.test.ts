import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseStylesPart } from '../../../src/parts/styles/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function makeStylesPart(xml: string, path = '/xl/styles.xml') {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        [path.slice(1)]: strToU8(xml),
    });
    const part = openPackage(archive).part(path);
    if (part === undefined) {
        throw new Error(`missing part ${path}`);
    }
    return part;
}

function expectInvalidStyles(xml: string): void {
    try {
        parseStylesPart(makeStylesPart(xml));
        expect.unreachable(`expected INVALID_STYLES for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe('INVALID_STYLES');
    }
}

describe('parts/styles (parseStylesPart)', () => {
    it('parses minimal <styleSheet> (Transitional & Strict), empty containers, and lazy rawXml()', () => {
        const minimal = parseStylesPart(makeStylesPart(`<styleSheet xmlns="${SPREADSHEET_NS}"/>`));
        expect(minimal.path).toBe('/xl/styles.xml');
        expect(minimal.numFmts).toEqual([]);
        expect(minimal.colors).toBeUndefined();

        const raw = minimal.rawXml();
        expect(raw.root.name).toBe('styleSheet');
        expect(minimal.rawXml()).toBe(raw);

        const strictEmpty = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_STRICT_NS}">
                    <numFmts count="0"/>
                    <colors><indexedColors/><mruColors/></colors>
                    <extLst><ext uri="{0000}"/></extLst>
                </styleSheet>`,
            ),
        );
        expect(strictEmpty.numFmts).toEqual([]);
        expect(strictEmpty.colors).toEqual({ indexedColors: [], mruColors: [] });
    });

    it('faithfully parses <numFmts> including ST_Xstring decoding and lexical unsignedInt', () => {
        const parsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_NS}">
                    <numFmts count="99">
                        <numFmt numFmtId="164" formatCode="&quot;¥&quot;#,##0.00"/>
                        <numFmt numFmtId=" +0177 " formatCode="yyyy_x002D_mm_x005F_x002D_dd"/>
                    </numFmts>
                </styleSheet>`,
            ),
        );

        expect(parsed.numFmts).toEqual([
            { numFmtId: 164, formatCode: '"¥"#,##0.00' },
            { numFmtId: 177, formatCode: 'yyyy-mm_x002D_dd' },
        ]);
    });

    it('faithfully parses <colors> (<indexedColors> and <mruColors> with full CT_Color attributes)', () => {
        const parsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_NS}">
                    <colors>
                        <indexedColors>
                            <rgbColor rgb="00000000"/>
                            <rgbColor rgb=" FFFF00AA "/>
                            <rgbColor/>
                        </indexedColors>
                        <mruColors>
                            <color auto="1"/>
                            <color indexed="64"/>
                            <color rgb="FF112233"/>
                            <color theme="4" tint="-0.25"/>
                            <color theme="0" tint="0.0"/>
                            <color/>
                        </mruColors>
                    </colors>
                </styleSheet>`,
            ),
        );

        expect(parsed.colors).toEqual({
            indexedColors: [{ rgb: '00000000' }, { rgb: 'FFFF00AA' }, { rgb: undefined }],
            mruColors: [
                {
                    auto: true,
                    indexed: undefined,
                    rgb: undefined,
                    theme: undefined,
                    tint: undefined,
                },
                { auto: undefined, indexed: 64, rgb: undefined, theme: undefined, tint: undefined },
                {
                    auto: undefined,
                    indexed: undefined,
                    rgb: 'FF112233',
                    theme: undefined,
                    tint: undefined,
                },
                { auto: undefined, indexed: undefined, rgb: undefined, theme: 4, tint: -0.25 },
                { auto: undefined, indexed: undefined, rgb: undefined, theme: 0, tint: 0 },
                {
                    auto: undefined,
                    indexed: undefined,
                    rgb: undefined,
                    theme: undefined,
                    tint: undefined,
                },
            ],
        });
    });

    it('rejects invalid root, duplicates, missing required attributes, and out-of-range values', () => {
        const badCases = [
            `<notStyleSheet xmlns="${SPREADSHEET_NS}"/>`,
            `<styleSheet xmlns="http://example.com/other"/>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts/><numFmts/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts count="-1"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts count="abc"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors/><colors/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><indexedColors/><indexedColors/></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors/><mruColors/></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt formatCode="0"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt numFmtId="164"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt numFmtId="-1" formatCode="0"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt numFmtId="4294967296" formatCode="0"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><indexedColors><rgbColor rgb="FF0000"/></indexedColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><indexedColors><rgbColor rgb="GGGGGGGG"/></indexedColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors><color auto="yes"/></mruColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors><color indexed="4294967296"/></mruColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors><color theme="-1"/></mruColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors><color rgb="1234"/></mruColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors><color tint="1.01"/></mruColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors><color tint="-1.01"/></mruColors></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors><color tint="0x1"/></mruColors></colors></styleSheet>`,
        ];

        for (const xml of badCases) {
            expectInvalidStyles(xml);
        }
    });
});
