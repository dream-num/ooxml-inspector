import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { SPREADSHEET_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { parseSharedStringsPart } from '../../../src/parts/shared-strings/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function makePart(path: string, xml: string) {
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

describe('parts/shared-strings (parseSharedStringsPart)', () => {
    it('streams plain/rich <si> items, excludes <rPh>, decodes ST_Xstring, and caches lazy xmlDocument()', () => {
        const part = makePart(
            '/xl/sharedStrings.xml',
            `<sst xmlns="${SPREADSHEET_STRICT_NS}" count="10" uniqueCount="4">
                <si><t>Plain</t></si>
                <si><t xml:space="preserve">  padded  </t></si>
                <si><r><t>Bold</t></r><r><rPr><b/></rPr><t>Normal_x000D_</t></r></si>
                <si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="0"/></si>
            </sst>`,
        );

        const parsed = parseSharedStringsPart(part);
        expect(parsed.path).toBe('/xl/sharedStrings.xml');
        expect(parsed.count).toBe(10);
        expect(parsed.uniqueCount).toBe(4);
        expect(parsed.si).toEqual([
            { t: 'Plain', r: [], rPh: [], phoneticPr: undefined },
            { t: '  padded  ', preserveSpace: true, r: [], rPh: [], phoneticPr: undefined },
            {
                t: undefined,
                r: [
                    { rPr: undefined, t: 'Bold' },
                    {
                        rPr: {
                            rFont: undefined,
                            charset: undefined,
                            family: undefined,
                            b: true,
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
                        t: 'Normal\r',
                    },
                ],
                rPh: [],
                phoneticPr: undefined,
            },
            {
                t: '東京',
                r: [],
                rPh: [{ sb: 0, eb: 2, t: 'トウキョウ' }],
                phoneticPr: { fontId: 0, type: undefined, alignment: undefined },
            },
        ]);

        const raw = parsed.xmlDocument();
        expect(raw.root.name).toBe('sst');
        expect(parsed.xmlDocument()).toBe(raw);
    });

    it('rejects non-<sst> root and malformed count/uniqueCount attributes', () => {
        const badCases = [
            `<notSst xmlns="${SPREADSHEET_NS}"/>`,
            `<sst xmlns="${SPREADSHEET_NS}" count="-1"/>`,
            `<sst xmlns="${SPREADSHEET_NS}" uniqueCount="4294967296"/>`,
        ];

        for (const xml of badCases) {
            try {
                parseSharedStringsPart(makePart('/xl/sharedStrings.xml', xml));
                expect.unreachable(`expected INVALID_SHARED_STRINGS for ${xml}`);
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_SHARED_STRINGS');
            }
        }
    });
});

it('共享字符串逐层继承 xml:space，直系文本和各运行段保留解码后的首尾空白', () => {
    const part = makePart(
        '/xl/sharedStrings.xml',
        `<sst xmlns="${SPREADSHEET_NS}" xml:space="preserve">
        <si xml:space="default">
            <r xml:space="preserve"><t> A </t></r>
            <r><t>_x000D_B&#9;</t></r>
        </si>
        <si><t xml:space="default"> C </t></si>
        <si><t space="default"> D </t></si>
    </sst>`,
    );
    const [runs, reset, inherited] = parseSharedStringsPart(part).si;
    expect(runs?.preserveSpace).toBeUndefined();
    expect(runs?.r).toMatchObject([
        { t: ' A ', preserveSpace: true },
        { t: '\rB\t', preserveSpace: false },
    ]);
    expect(reset).toMatchObject({ t: ' C ', preserveSpace: false });
    expect(inherited).toMatchObject({ t: ' D ', preserveSpace: true });
});
