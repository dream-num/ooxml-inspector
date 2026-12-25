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
    it('parses minimal <styleSheet> (Transitional & Strict), empty containers, and lazy xmlDocument()', () => {
        const minimal = parseStylesPart(makeStylesPart(`<styleSheet xmlns="${SPREADSHEET_NS}"/>`));
        expect(minimal.path).toBe('/xl/styles.xml');
        expect(minimal.numFmts).toEqual([]);
        expect(minimal.fonts).toEqual([]);
        expect(minimal.fills).toEqual([]);
        expect(minimal.borders).toEqual([]);
        expect(minimal.cellStyleXfs).toEqual([]);
        expect(minimal.cellXfs).toEqual([]);
        expect(minimal.cellStyles).toEqual([]);
        expect(minimal.dxfs).toEqual([]);
        expect(minimal.tableStyles).toBeUndefined();
        expect(minimal.colors).toBeUndefined();

        const raw = minimal.xmlDocument();
        expect(raw.root.name).toBe('styleSheet');
        expect(minimal.xmlDocument()).toBe(raw);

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

    it('faithfully parses <fonts> with all 15 CT_Font properties, omitted vs false booleans, and any child order', () => {
        const parsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_NS}">
                    <fonts count="3">
                        <font/>
                        <font>
                            <b/>
                            <i val="0"/>
                            <strike val="true"/>
                            <outline val="false"/>
                            <shadow/>
                            <condense val="1"/>
                            <extend val="0"/>
                            <u/>
                            <sz val="14.5"/>
                            <color rgb="FFFF0000"/>
                            <name val="Arial_x0020_Bold"/>
                            <family val="2"/>
                            <charset val="134"/>
                            <vertAlign val="superscript"/>
                            <scheme val="major"/>
                        </font>
                        <font>
                            <u val="doubleAccounting"/>
                            <vertAlign val="subscript"/>
                            <scheme val="none"/>
                            <family val="-0"/>
                            <charset val="-1"/>
                        </font>
                    </fonts>
                </styleSheet>`,
            ),
        );

        expect(parsed.fonts).toEqual([
            {
                name: undefined,
                charset: undefined,
                family: undefined,
                b: undefined,
                i: undefined,
                strike: undefined,
                outline: undefined,
                shadow: undefined,
                condense: undefined,
                extend: undefined,
                color: undefined,
                sz: undefined,
                u: undefined,
                vertAlign: undefined,
                scheme: undefined,
            },
            {
                name: 'Arial Bold',
                charset: 134,
                family: 2,
                b: true,
                i: false,
                strike: true,
                outline: false,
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
                sz: 14.5,
                u: 'single',
                vertAlign: 'superscript',
                scheme: 'major',
            },
            {
                name: undefined,
                charset: -1,
                family: 0,
                b: undefined,
                i: undefined,
                strike: undefined,
                outline: undefined,
                shadow: undefined,
                condense: undefined,
                extend: undefined,
                color: undefined,
                sz: undefined,
                u: 'doubleAccounting',
                vertAlign: 'subscript',
                scheme: 'none',
            },
        ]);
    });

    it('faithfully parses <fills> (<patternFill>, <gradientFill>, and empty <fill/>)', () => {
        const parsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_NS}">
                    <fills count="4">
                        <fill/>
                        <fill>
                            <patternFill patternType="solid">
                                <fgColor theme="4" tint="0.5"/>
                                <bgColor indexed="65"/>
                            </patternFill>
                        </fill>
                        <fill>
                            <patternFill><bgColor rgb="FFFFC7CE"/></patternFill>
                        </fill>
                        <fill>
                            <gradientFill type="path" degree="90" left="0.5" right="0.5" top="0.25" bottom="0.75">
                                <stop position="0"><color rgb="FFFFFFFF"/></stop>
                                <stop position="1"><color theme="4" tint="-0.25"/></stop>
                            </gradientFill>
                        </fill>
                    </fills>
                </styleSheet>`,
            ),
        );

        expect(parsed.fills).toEqual([
            { patternFill: undefined, gradientFill: undefined },
            {
                patternFill: {
                    patternType: 'solid',
                    fgColor: {
                        auto: undefined,
                        indexed: undefined,
                        rgb: undefined,
                        theme: 4,
                        tint: 0.5,
                    },
                    bgColor: {
                        auto: undefined,
                        indexed: 65,
                        rgb: undefined,
                        theme: undefined,
                        tint: undefined,
                    },
                },
                gradientFill: undefined,
            },
            {
                patternFill: {
                    patternType: undefined,
                    fgColor: undefined,
                    bgColor: {
                        auto: undefined,
                        indexed: undefined,
                        rgb: 'FFFFC7CE',
                        theme: undefined,
                        tint: undefined,
                    },
                },
                gradientFill: undefined,
            },
            {
                patternFill: undefined,
                gradientFill: {
                    type: 'path',
                    degree: 90,
                    left: 0.5,
                    right: 0.5,
                    top: 0.25,
                    bottom: 0.75,
                    stops: [
                        {
                            position: 0,
                            color: {
                                auto: undefined,
                                indexed: undefined,
                                rgb: 'FFFFFFFF',
                                theme: undefined,
                                tint: undefined,
                            },
                        },
                        {
                            position: 1,
                            color: {
                                auto: undefined,
                                indexed: undefined,
                                rgb: undefined,
                                theme: 4,
                                tint: -0.25,
                            },
                        },
                    ],
                },
            },
        ]);
    });

    it('faithfully parses <borders> distinguishing empty side tags from omitted sides and supporting Strict start/end', () => {
        const parsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_NS}">
                    <borders count="3">
                        <border/>
                        <border diagonalUp="1" diagonalDown="0" outline="0">
                            <left/>
                            <right style="thick"><color rgb="FFFF0000"/></right>
                            <top style="thin"><color indexed="64"/></top>
                            <bottom style="double"/>
                            <diagonal style="dotted"><color theme="4" tint="0.5"/></diagonal>
                            <vertical style="hair"/>
                            <horizontal style="slantDashDot"/>
                        </border>
                        <border>
                            <start style="mediumDashed"><color auto="1"/></start>
                            <end style="dashDotDot"/>
                        </border>
                    </borders>
                </styleSheet>`,
            ),
        );

        expect(parsed.borders).toEqual([
            {
                diagonalUp: undefined,
                diagonalDown: undefined,
                outline: undefined,
                left: undefined,
                right: undefined,
                start: undefined,
                end: undefined,
                top: undefined,
                bottom: undefined,
                diagonal: undefined,
                vertical: undefined,
                horizontal: undefined,
            },
            {
                diagonalUp: true,
                diagonalDown: false,
                outline: false,
                left: { style: undefined, color: undefined },
                right: {
                    style: 'thick',
                    color: {
                        auto: undefined,
                        indexed: undefined,
                        rgb: 'FFFF0000',
                        theme: undefined,
                        tint: undefined,
                    },
                },
                start: undefined,
                end: undefined,
                top: {
                    style: 'thin',
                    color: {
                        auto: undefined,
                        indexed: 64,
                        rgb: undefined,
                        theme: undefined,
                        tint: undefined,
                    },
                },
                bottom: { style: 'double', color: undefined },
                diagonal: {
                    style: 'dotted',
                    color: {
                        auto: undefined,
                        indexed: undefined,
                        rgb: undefined,
                        theme: 4,
                        tint: 0.5,
                    },
                },
                vertical: { style: 'hair', color: undefined },
                horizontal: { style: 'slantDashDot', color: undefined },
            },
            {
                diagonalUp: undefined,
                diagonalDown: undefined,
                outline: undefined,
                left: undefined,
                right: undefined,
                start: {
                    style: 'mediumDashed',
                    color: {
                        auto: true,
                        indexed: undefined,
                        rgb: undefined,
                        theme: undefined,
                        tint: undefined,
                    },
                },
                end: { style: 'dashDotDot', color: undefined },
                top: undefined,
                bottom: undefined,
                diagonal: undefined,
                vertical: undefined,
                horizontal: undefined,
            },
        ]);

        const strictParsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_STRICT_NS}">
                    <borders count="1">
                        <border>
                            <start style="thin"><color rgb="FF112233"/></start>
                            <end style="medium"/>
                        </border>
                    </borders>
                </styleSheet>`,
            ),
        );
        expect(strictParsed.borders).toHaveLength(1);
        expect(strictParsed.borders[0]?.start).toEqual({
            style: 'thin',
            color: {
                auto: undefined,
                indexed: undefined,
                rgb: 'FF112233',
                theme: undefined,
                tint: undefined,
            },
        });
        expect(strictParsed.borders[0]?.end).toEqual({ style: 'medium', color: undefined });
    });

    it('faithfully parses <cellStyleXfs>, <cellXfs>, <alignment>, <protection>, and <cellStyles>', () => {
        const parsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_NS}">
                    <cellStyleXfs count="1">
                        <xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyNumberFormat="0" applyAlignment="1">
                            <alignment vertical="center"/>
                        </xf>
                    </cellStyleXfs>
                    <cellXfs count="2">
                        <xf/>
                        <xf numFmtId="164" fontId="1" fillId="2" borderId="3" xfId="0" quotePrefix="1" pivotButton="0" applyNumberFormat="1" applyFont="1" applyFill="0" applyBorder="1" applyAlignment="1" applyProtection="1">
                            <alignment horizontal="centerContinuous" vertical="distributed" textRotation="120" wrapText="1" indent="2" relativeIndent="-1" justifyLastLine="1" shrinkToFit="0" readingOrder="2"/>
                            <protection locked="0" hidden="1"/>
                            <extLst><ext uri="{1234}"/></extLst>
                        </xf>
                    </cellXfs>
                    <cellStyles count="2">
                        <cellStyle name="Normal_x0020_Style" xfId="0" builtinId="0" iLevel="1" hidden="0" customBuiltin="1"/>
                        <cellStyle xfId="0"/>
                    </cellStyles>
                </styleSheet>`,
            ),
        );

        expect(parsed.cellStyleXfs).toEqual([
            {
                extLst: [],
                numFmtId: 0,
                fontId: 0,
                fillId: 0,
                borderId: 0,
                xfId: undefined,
                quotePrefix: undefined,
                pivotButton: undefined,
                applyNumberFormat: false,
                applyFont: undefined,
                applyFill: undefined,
                applyBorder: undefined,
                applyAlignment: true,
                applyProtection: undefined,
                alignment: {
                    horizontal: undefined,
                    vertical: 'center',
                    textRotation: undefined,
                    wrapText: undefined,
                    indent: undefined,
                    relativeIndent: undefined,
                    justifyLastLine: undefined,
                    shrinkToFit: undefined,
                    readingOrder: undefined,
                },
                protection: undefined,
            },
        ]);

        expect(parsed.cellXfs).toEqual([
            {
                extLst: [],
                numFmtId: undefined,
                fontId: undefined,
                fillId: undefined,
                borderId: undefined,
                xfId: undefined,
                quotePrefix: undefined,
                pivotButton: undefined,
                applyNumberFormat: undefined,
                applyFont: undefined,
                applyFill: undefined,
                applyBorder: undefined,
                applyAlignment: undefined,
                applyProtection: undefined,
                alignment: undefined,
                protection: undefined,
            },
            {
                extLst: [expect.objectContaining({ type: 'unknown', uri: '{1234}' })],
                numFmtId: 164,
                fontId: 1,
                fillId: 2,
                borderId: 3,
                xfId: 0,
                quotePrefix: true,
                pivotButton: false,
                applyNumberFormat: true,
                applyFont: true,
                applyFill: false,
                applyBorder: true,
                applyAlignment: true,
                applyProtection: true,
                alignment: {
                    horizontal: 'centerContinuous',
                    vertical: 'distributed',
                    textRotation: 120,
                    wrapText: true,
                    indent: 2,
                    relativeIndent: -1,
                    justifyLastLine: true,
                    shrinkToFit: false,
                    readingOrder: 2,
                },
                protection: {
                    locked: false,
                    hidden: true,
                },
            },
        ]);

        expect(parsed.cellStyles).toEqual([
            {
                name: 'Normal Style',
                xfId: 0,
                builtinId: 0,
                iLevel: 1,
                hidden: false,
                customBuiltin: true,
                uid: undefined,
                extLst: [],
            },
            {
                name: undefined,
                xfId: 0,
                builtinId: undefined,
                iLevel: undefined,
                hidden: undefined,
                customBuiltin: undefined,
                uid: undefined,
                extLst: [],
            },
        ]);
    });

    it('faithfully parses <dxfs> and <tableStyles> (incl. custom tableStyle without ST_Xstring decoding)', () => {
        const parsed = parseStylesPart(
            makeStylesPart(
                `<styleSheet xmlns="${SPREADSHEET_NS}">
                    <dxfs count="2">
                        <dxf/>
                        <dxf>
                            <font><b/><i val="0"/><color rgb="FF9C0006"/></font>
                            <numFmt numFmtId="164" formatCode="0.00"/>
                            <fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>
                            <alignment horizontal="right"/>
                            <border><bottom style="thin"><color rgb="FF000000"/></bottom></border>
                            <protection locked="0"/>
                            <extLst><ext uri="{9999}"/></extLst>
                        </dxf>
                    </dxfs>
                    <tableStyles count="1" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16">
                        <tableStyle name="Custom_x0020_Style" pivot="0" table="1" count="2">
                            <tableStyleElement type="wholeTable" dxfId="0"/>
                            <tableStyleElement type="firstRowStripe" size="2" dxfId="1"/>
                        </tableStyle>
                    </tableStyles>
                </styleSheet>`,
            ),
        );

        expect(parsed.dxfs).toHaveLength(2);
        expect(parsed.dxfs[0]).toEqual({
            extLst: [],
            font: undefined,
            numFmt: undefined,
            fill: undefined,
            alignment: undefined,
            border: undefined,
            protection: undefined,
        });
        expect(parsed.dxfs[1]).toMatchObject({
            extLst: [{ type: 'unknown', uri: '{9999}' }],
            font: { b: true, i: false, color: { rgb: 'FF9C0006' } },
            numFmt: { numFmtId: 164, formatCode: '0.00' },
            fill: {
                patternFill: {
                    patternType: undefined,
                    fgColor: undefined,
                    bgColor: { rgb: 'FFFFC7CE' },
                },
                gradientFill: undefined,
            },
            alignment: { horizontal: 'right' },
            border: { bottom: { style: 'thin', color: { rgb: 'FF000000' } } },
            protection: { locked: false, hidden: undefined },
        });

        expect(parsed.tableStyles).toEqual({
            count: 1,
            defaultTableStyle: 'TableStyleMedium2',
            defaultPivotStyle: 'PivotStyleLight16',
            tableStyles: [
                {
                    name: 'Custom_x0020_Style',
                    count: 2,
                    uid: undefined,
                    pivot: false,
                    table: true,
                    tableStyleElements: [
                        { type: 'wholeTable', size: undefined, dxfId: 0 },
                        { type: 'firstRowStripe', size: 2, dxfId: 1 },
                    ],
                },
            ],
        });
    });

    it('Strict 表样式按命名空间读取标识，保留两层计数和各自的省略状态', () => {
        const uid = '{ABCDEF01-2345-6789-ABCD-0123456789AB}';
        const doc = `<styleSheet xmlns="${SPREADSHEET_STRICT_NS}"
            xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2016/revision9"
            xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">
            <tableStyles count="0">
                <tableStyle name="A" count="4294967295" r:uid=" ${uid}&#xD;" xr:uid="other"/>
                <tableStyle name="B" uid="other" xr:uid="other"/>
                <tableStyle name="C" count="0"/>
            </tableStyles>
        </styleSheet>`;
        const styles = parseStylesPart(makeStylesPart(doc)).tableStyles;
        expect(styles?.count).toBe(0);
        expect(styles?.tableStyles.map((s) => [s.name, s.count, s.uid])).toStrictEqual([
            ['A', 4294967295, uid],
            ['B', undefined, undefined],
            ['C', 0, undefined],
        ]);
        const omitted = parseStylesPart(makeStylesPart(doc.replace(' count="0"', '')));
        expect(omitted.tableStyles?.count).toBeUndefined();
        expect(omitted.tableStyles?.tableStyles).toHaveLength(3);
    });

    it.each(['', '{abcdef01-2345-6789-ABCD-0123456789AB}', 'ABCDEF01-2345-6789-ABCD-0123456789AB'])(
        '拒绝不符合 ST_Guid 的表样式修订标识 %s',
        (uid) => {
            expectInvalidStyles(`<styleSheet xmlns="${SPREADSHEET_NS}"
                xmlns:xr9="http://schemas.microsoft.com/office/spreadsheetml/2016/revision9">
                <tableStyles><tableStyle name="A" xr9:uid="${uid}"/></tableStyles>
            </styleSheet>`);
        },
    );

    it('rejects invalid root, duplicates, missing required attributes, and out-of-range values', () => {
        const badCases = [
            `<notStyleSheet xmlns="${SPREADSHEET_NS}"/>`,
            `<styleSheet xmlns="http://example.com/other"/>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts/><numFmts/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts count="-1"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts count="abc"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts/><fonts/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts count="-1"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills/><fills/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills count="bad"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><borders/><borders/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><borders count="-1"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellStyleXfs/><cellStyleXfs/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs/><cellXfs/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellStyles/><cellStyles/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><dxfs/><dxfs/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><dxfs count="-1"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><dxfs><dxf><font/><font/></dxf></dxfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><dxfs><dxf><font/><constructor/><font/></dxf></dxfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><dxfs><dxf><fill/><font/></dxf></dxfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles/><tableStyles/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles count="bad"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles><tableStyle/></tableStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles><tableStyle name="T" count="-1"/></tableStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles><tableStyle name="T" pivot="yes"/></tableStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles><tableStyle name="T"><tableStyleElement/></tableStyle></tableStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles><tableStyle name="T"><tableStyleElement type="unknown"/></tableStyle></tableStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles><tableStyle name="T"><tableStyleElement type="wholeTable" size="-1"/></tableStyle></tableStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><tableStyles><tableStyle name="T"><tableStyleElement type="wholeTable" dxfId="abc"/></tableStyle></tableStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs count="bad"/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf numFmtId="-1"/></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf applyFont="yes"/></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><alignment/><alignment/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><protection/><alignment/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><protection/><protection/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><alignment horizontal="middle"/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><alignment vertical="middle"/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><alignment textRotation="-1"/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><alignment wrapText="yes"/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><alignment relativeIndent="abc"/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellXfs><xf><protection locked="yes"/></xf></cellXfs></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellStyles><cellStyle name="NoXfId"/></cellStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><cellStyles><cellStyle xfId="0" hidden="yes"/></cellStyles></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><borders><border diagonalUp="yes"/></borders></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><borders><border><left/><left/></border></borders></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><borders><border><top style="bogus"/></border></borders></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><borders><border><top style="thin"><color rgb="FF000000"/><color rgb="FFFFFFFF"/></top></border></borders></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><patternFill/><gradientFill/></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><patternFill/><patternFill/></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><patternFill patternType="bogus"/></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><patternFill><fgColor/><fgColor/></patternFill></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><patternFill><bgColor/><fgColor/></patternFill></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><patternFill><bgColor/><bgColor/></patternFill></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><gradientFill type="radial"/></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><gradientFill degree="abc"/></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><gradientFill><stop><color rgb="FFFFFFFF"/></stop></gradientFill></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><gradientFill><stop position="0"/></gradientFill></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fills><fill><gradientFill><stop position="0"><color rgb="FFFFFFFF"/><color rgb="FF000000"/></stop></gradientFill></fill></fills></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><b/><b/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><name/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><charset val="abc"/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><family val="15"/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><b val="yes"/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><sz/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><sz val="NaN"/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><u val="triple"/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><vertAlign val="middle"/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><fonts><font><scheme val="custom"/></font></fonts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors/><colors/></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><indexedColors/><indexedColors/></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><mruColors/><mruColors/></colors></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt formatCode="0"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt numFmtId="164"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt numFmtId="-1" formatCode="0"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><numFmts><numFmt numFmtId="4294967296" formatCode="0"/></numFmts></styleSheet>`,
            `<styleSheet xmlns="${SPREADSHEET_NS}"><colors><indexedColors><rgbColor rgb="FF00001"/></indexedColors></colors></styleSheet>`,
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

    it('样式表 dxf 仍跳过未建模的子项和外来命名空间', () => {
        const xml = `<styleSheet xmlns="${SPREADSHEET_NS}" xmlns:f="urn:other">
        <dxfs><dxf><other/><f:font/><font><b/></font></dxf></dxfs>
    </styleSheet>`;
        const part = parseStylesPart(makeStylesPart(xml));
        expect(part.dxfs[0]?.font?.b).toBe(true);
        expect(part.xmlDocument().findFirst('other')).toBeDefined();
    });
});

describe('命名样式的标识与扩展', () => {
    const revision = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
    const uid = '{67521E75-2041-BE45-BBEE-E33ADD7478FB}';
    function parse(styles: string, ns = SPREADSHEET_NS) {
        return parseStylesPart(
            makeStylesPart(`<styleSheet xmlns="${ns}" xmlns:rev="${revision}" xmlns:x="urn:other">
   <cellStyles>${styles}</cellStyles>
   <extLst><ext uri="urn:root"><x:root/></ext></extLst>
  </styleSheet>`),
        );
    }
    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '按命名空间和读取位置区分样式与顶层扩展 %s',
        (ns) => {
            const part = parse(
                `<cellStyle xfId="0" rev:uid=" ${uid} "><x:extLst/><extLst>
     <ext uri="urn:first"><x:flag v="1"/></ext>
     <ext><x:second/></ext>
   </extLst></cellStyle>
   <cellStyle xfId="1" uid="bad" x:uid="bad"><extLst/></cellStyle>
   <cellStyle xfId="1" rev:uid="${uid}"/>`,
                ns,
            );
            expect(part.cellStyles.map((s) => s.uid)).toEqual([uid, undefined, uid]);
            const extensions = part.cellStyles[0]?.extLst;
            expect(extensions).toMatchObject([
                { type: 'unknown', uri: 'urn:first' },
                { type: 'unknown', uri: undefined },
            ]);
            expect(extensions?.[0]?.node.child('flag', 'urn:other')?.attr('v')).toBe('1');
            expect(extensions?.[1]?.node.child('second', 'urn:other')).toBeDefined();
            expect(() => JSON.stringify(part.cellStyles)).not.toThrow();
            expect(part.cellStyles[1]?.extLst).toEqual([]);
            expect(part.cellStyles[2]?.extLst).toEqual([]);
            expect(part.extLst.map((e) => e.uri)).toEqual(['urn:root']);
        },
    );
    it.each([
        '<cellStyle xfId="0" rev:uid=""/>',
        `<cellStyle xfId="0" rev:uid="${uid.toLowerCase()}"/>`,
        `<cellStyle xfId="0" rev:uid="${uid.slice(1, -1)}"/>`,
        '<cellStyle xfId="0"><extLst/><extLst/></cellStyle>',
        '<cellStyle xfId="0"><extLst><bad/></extLst></cellStyle>',
        '<cellStyle xfId="0"><unexpected/></cellStyle>',
    ])('按样式表路径报告非法声明 %#', (style) => {
        expect(() => parse(style)).toThrowError(
            expect.objectContaining({ code: 'INVALID_STYLES', path: '/xl/styles.xml' }),
        );
    });
});

describe('样式表中的切片器和时间线扩展', () => {
    const slicer = '{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}';
    const timeline = '{9260A510-F301-46A8-8635-F512D64BE5F5}';
    const sheet = (ext: string, ns = SPREADSHEET_NS) =>
        `<styleSheet xmlns="${ns}" xmlns:s="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
        xmlns:t="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><extLst>${ext}</extLst></styleSheet>`;
    const wrap = (uri: string, body: string) => `<ext uri="${uri}">${body}</ext>`;
    const list = (body: string) =>
        `<s:slicerStyles defaultSlicerStyle="Light">${body}</s:slicerStyles>`;
    const style = (body: string) => `<s:slicerStyle name="Region">${body}</s:slicerStyle>`;
    const elements = (body: string) => `<s:slicerStyleElements>${body}</s:slicerStyleElements>`;
    const selected = '<s:slicerStyleElement type="selectedItemWithData" dxfId="0"/>';

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '按 URI 和命名空间分派，保留声明顺序与省略值 %s',
        (ns) => {
            const states = elements(
                `${selected}<s:slicerStyleElement type="hoveredUnselectedItemWithNoData"/>`,
            );
            const slicers = list(`${style(states)}<s:slicerStyle name=" _x0041_ "/>`);
            const timelines = `<t:timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1">
                <t:timelineStyle name="Region"><t:timelineStyleElements>
                    <t:timelineStyleElement type="selectionLabel" dxfId="4294967295"/>
                    <t:timelineStyleElement type="selectedTimeBlockSpace"/>
                </t:timelineStyleElements></t:timelineStyle></t:timelineStyles>`;
            const xml = sheet(
                wrap(slicer, slicers) + wrap('other', list('')) + wrap(timeline, timelines),
                ns,
            );
            const part = parseStylesPart(makeStylesPart(xml));
            const [a, unknown, b] = part.extLst;
            expect(a).toStrictEqual({
                type: 'slicerStyles',
                uri: slicer,
                defaultSlicerStyle: 'Light',
                slicerStyles: [
                    {
                        name: 'Region',
                        slicerStyleElements: [
                            { type: 'selectedItemWithData', dxfId: 0 },
                            { type: 'hoveredUnselectedItemWithNoData', dxfId: undefined },
                        ],
                    },
                    { name: ' _x0041_ ', slicerStyleElements: undefined },
                ],
            });
            expect(
                unknown?.type === 'unknown' &&
                    unknown.node.findFirst('slicerStyles')?.attr('defaultSlicerStyle'),
            ).toBe('Light');
            expect(b).toStrictEqual({
                type: 'timelineStyles',
                uri: timeline,
                defaultTimelineStyle: 'TimeSlicerStyleLight1',
                timelineStyles: [
                    {
                        name: 'Region',
                        timelineStyleElements: [
                            { type: 'selectionLabel', dxfId: 4294967295 },
                            { type: 'selectedTimeBlockSpace', dxfId: undefined },
                        ],
                    },
                ],
            });
            expect(part.dxfs).toEqual([]);
            expect(part.xmlDocument().findFirst('slicerStyle')?.attr('name')).toBe('Region');
        },
    );

    it.each([
        '',
        '<s:slicerStyles/>',
        '<t:slicerStyles defaultSlicerStyle="A"/>',
        list('') + list(''),
        list('<s:slicerStyle/>'),
        list('<s:other/>'),
        list(style('') + style('')),
        list(style('<s:slicerStyleElements/>')),
        list(style(elements(selected) + elements(selected))),
        list(style(elements(selected + selected))),
        list(style(elements('<s:slicerStyleElement/>'))),
        list(style(elements('<s:slicerStyleElement type="selectionLabel"/>'))),
        list(style(elements('<s:slicerStyleElement type="selectedItemWithData" dxfId="-1"/>'))),
        list(
            style(
                elements(
                    '<s:slicerStyleElement type="selectedItemWithData"><s:bad/></s:slicerStyleElement>',
                ),
            ),
        ),
        list(style(elements('<t:slicerStyleElement type="selectedItemWithData"/>'))),
    ])('拒绝非法切片器样式 %#', (body) => expectInvalidStyles(sheet(wrap(slicer, body))));
    it('扩展差量格式与顶层 dxfs 分开保留', () => {
        const ext = wrap(
            '{46F421CA-312F-682F-3DD2-61675219B42D}',
            '<s:dxfs count="1"><dxf/></s:dxfs>',
        );
        const part = parseStylesPart(
            makeStylesPart(sheet(wrap(slicer, list(style(elements(selected)))) + ext)),
        );
        expect(part.dxfs).toEqual([]);
        const formats = part.extLst[1];
        expect(formats?.type === 'unknown' && formats.node.findFirst('dxf')?.namespace).toBe(
            SPREADSHEET_NS,
        );
    });
    it('不同扩展内同类样式名称仍需唯一', () => {
        expectInvalidStyles(
            sheet(wrap(slicer, list(style(''))) + wrap(slicer.toUpperCase(), list(style('')))),
        );
    });
    it.each([
        '<t:timelineStyles/>',
        '<t:timelineStyles defaultTimelineStyle="A"><t:timelineStyle/></t:timelineStyles>',
        ...[
            '',
            '<t:timelineStyleElement type="selectedItemWithData"/>',
            '<t:timelineStyleElement type="periodLabel1" dxfId="4294967296"/>',
            '<t:timelineStyleElement type="timeLevel"/><t:timelineStyleElement type="timeLevel"/>',
        ].map(
            (body) =>
                `<t:timelineStyles defaultTimelineStyle="A"><t:timelineStyle name="B"><t:timelineStyleElements>${body}</t:timelineStyleElements></t:timelineStyle></t:timelineStyles>`,
        ),
    ])('拒绝非法时间线样式 %#', (body) => expectInvalidStyles(sheet(wrap(timeline, body))));
});
