import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { openWorkbook } from '../../../src/index.js';
import { parseExternalLinkPart } from '../../../src/parts/external-links/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XXL21 = 'http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021';

function externalBookXml(children: string): string {
    return `<externalLink xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:xxl21="${XXL21}">
        <externalBook r:id="rId1">${children}</externalBook>
    </externalLink>`;
}

function makeExternalLinkPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/externalLinks/externalLink1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/externalLinks/externalLink1.xml');
    if (part === undefined) {
        throw new Error('missing externalLink part');
    }
    return part;
}

function expectExtLinkError(xml: string, code = 'INVALID_EXTERNAL_LINK'): void {
    try {
        parseExternalLinkPart(makeExternalLinkPart(xml));
        expect.unreachable(`expected ${code} for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}

describe('parts/external-links (parseExternalLinkPart & FWorkbook.parts.externalLinks)', () => {
    it('faithfully parses externalBook, ddeLink, oleLink (Transitional & Strict), and xmlDocument()', () => {
        const bookPart = makeExternalLinkPart(
            `<externalLink xmlns="${SPREADSHEET_NS}" xmlns:xxl21="${XXL21}">
                <externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1">
                    <xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId2"/></xxl21:alternateUrls>
                    <sheetNames><sheetName val="Sheet_x0020_1"/><sheetName/></sheetNames>
                    <definedNames><definedName name="Rate" refersTo="=Sheet1!$A$1" sheetId="0"/></definedNames>
                    <sheetDataSet>
                        <sheetData sheetId="0" refreshError="0">
                            <row r="1">
                                <cell r="a1"><v>42.5</v></cell>
                                <cell r="B1" t="str" vm="2"><v>Hello_x000A_World</v></cell>
                                <cell t="b"><v>1</v></cell>
                            </row>
                        </sheetData>
                    </sheetDataSet>
                </externalBook>
                <extLst><ext uri="{00000000-0000-0000-0000-000000000000}"/></extLst>
            </externalLink>`,
        );

        const parsed = parseExternalLinkPart(bookPart);
        expect(parsed.path).toBe('/xl/externalLinks/externalLink1.xml');
        expect(parsed.rawPart).toBe(bookPart);
        expect(parsed.ddeLink).toBeUndefined();
        expect(parsed.oleLink).toBeUndefined();
        expect(parsed.externalBook).toEqual({
            rId: 'rId1',
            alternateUrls: {
                driveId: undefined,
                itemId: undefined,
                absoluteUrl: { rId: 'rId2' },
                relativeUrl: undefined,
            },
            sheetNames: [{ val: 'Sheet 1' }, { val: undefined }],
            definedNames: [{ name: 'Rate', refersTo: '=Sheet1!$A$1', sheetId: 0 }],
            sheetDataSet: [
                {
                    sheetId: 0,
                    refreshError: false,
                    rows: [
                        {
                            r: 1,
                            cells: [
                                { r: 'A1', t: undefined, vm: undefined, v: '42.5' },
                                { r: 'B1', t: 'str', vm: 2, v: 'Hello\nWorld' },
                                { r: undefined, t: 'b', vm: undefined, v: '1' },
                            ],
                        },
                    ],
                },
            ],
        });
        const doc = parsed.xmlDocument();
        expect(doc.root.name).toBe('externalLink');
        expect(parsed.xmlDocument()).toBe(doc);

        const ddeParsed = parseExternalLinkPart(
            makeExternalLinkPart(
                `<externalLink xmlns="${SPREADSHEET_STRICT_NS}">
                    <ddeLink ddeService="MyApp" ddeTopic="Prices">
                        <ddeItems>
                            <ddeItem name="AAPL" advise="1">
                                <values rows="1" cols="2">
                                    <value t="n"><val>195.2</val></value>
                                    <value t="str"><val>USD</val></value>
                                </values>
                            </ddeItem>
                        </ddeItems>
                    </ddeLink>
                </externalLink>`,
            ),
        );
        expect(ddeParsed.ddeLink).toEqual({
            ddeService: 'MyApp',
            ddeTopic: 'Prices',
            ddeItems: [
                {
                    name: 'AAPL',
                    ole: undefined,
                    advise: true,
                    preferPic: undefined,
                    values: {
                        rows: 1,
                        cols: 2,
                        values: [
                            { t: 'n', val: '195.2' },
                            { t: 'str', val: 'USD' },
                        ],
                    },
                },
            ],
        });

        const oleParsed = parseExternalLinkPart(
            makeExternalLinkPart(
                `<externalLink xmlns="${SPREADSHEET_STRICT_NS}">
                    <oleLink xmlns:r="${OFFICE_REL_STRICT_NS}" r:id="rId5" progId="Word.Document.12">
                        <oleItems><oleItem name="Bookmark1" icon="0" preferPic="1"/></oleItems>
                    </oleLink>
                </externalLink>`,
            ),
        );
        expect(oleParsed.oleLink).toEqual({
            rId: 'rId5',
            progId: 'Word.Document.12',
            oleItems: [{ name: 'Bookmark1', icon: false, advise: undefined, preferPic: true }],
        });
    });

    it('区分空的替代 URL 容器和其他命名空间的同名扩展', () => {
        const empty = makeExternalLinkPart(externalBookXml('<xxl21:alternateUrls/>'));
        expect(parseExternalLinkPart(empty).externalBook?.alternateUrls).toStrictEqual({
            driveId: undefined,
            itemId: undefined,
            absoluteUrl: undefined,
            relativeUrl: undefined,
        });

        const xml = externalBookXml(
            '<other:alternateUrls xmlns:other="urn:other"><xxl21:alternateUrls/></other:alternateUrls>',
        );
        const part = parseExternalLinkPart(makeExternalLinkPart(xml));
        expect(part.externalBook?.alternateUrls).toBeUndefined();
        expect(part.xmlDocument().descendants('alternateUrls', 'urn:other')).toHaveLength(1);
    });

    it('保留服务标识和两种 URL 的关系标识原文，无需对应关系', () => {
        const xml =
            externalBookXml(`<alt:alternateUrls xmlns:alt="${XXL21}" driveId=" _x0041_ " itemId="">
            <alt:absoluteUrl r:id=" rId2 "/>
            <alt:relativeUrl r:id="rId3"/>
        </alt:alternateUrls>`);
        expect(
            parseExternalLinkPart(makeExternalLinkPart(xml)).externalBook?.alternateUrls,
        ).toStrictEqual({
            driveId: ' _x0041_ ',
            itemId: '',
            absoluteUrl: { rId: ' rId2 ' },
            relativeUrl: { rId: 'rId3' },
        });
    });

    it('Strict 主引用与扩展的 Transitional 相对 URL 引用分别读取', () => {
        const part = makeExternalLinkPart(
            `<externalLink xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}" xmlns:xxl21="${XXL21}">
                <externalBook r:id="rId1">
                    <xxl21:alternateUrls itemId="item">
                        <xxl21:relativeUrl xmlns:r="${OFFICE_REL_NS}" r:id="rId2"/>
                    </xxl21:alternateUrls>
                </externalBook>
            </externalLink>`,
        );
        const book = parseExternalLinkPart(part).externalBook;
        expect(book?.rId).toBe('rId1');
        expect(book?.alternateUrls).toStrictEqual({
            driveId: undefined,
            itemId: 'item',
            absoluteUrl: undefined,
            relativeUrl: { rId: 'rId2' },
        });
    });

    it.each([
        '<xxl21:alternateUrls/><xxl21:alternateUrls/>',
        '<xxl21:absoluteUrl r:id="rId2"/>',
        '<definedNames/><xxl21:alternateUrls/><sheetNames><sheetName val="S"/></sheetNames>',
    ])('拒绝 externalBook 中重复、位置错误或乱序的元素 %s', (children) => {
        expectExtLinkError(externalBookXml(children));
    });

    it.each([
        '<xxl21:absoluteUrl/>',
        '<xxl21:relativeUrl/>',
        '<xxl21:absoluteUrl r:id=""/>',
        '<xxl21:relativeUrl r:id=""/>',
        '<xxl21:absoluteUrl r:id=" &#x9;&#xA;&#xD;"/>',
        '<xxl21:relativeUrl r:id=" "/>',
        '<xxl21:absoluteUrl id="rId2"/>',
        `<xxl21:relativeUrl xmlns:r="${OFFICE_REL_STRICT_NS}" r:id="rId2"/>`,
        '<xxl21:absoluteUrl r:id="rId2"/><xxl21:absoluteUrl r:id="rId3"/>',
        '<xxl21:relativeUrl r:id="rId2"/><xxl21:relativeUrl r:id="rId3"/>',
        '<xxl21:relativeUrl r:id="rId2"/><xxl21:absoluteUrl r:id="rId3"/>',
        '<xxl21:unknown/>',
        '<absoluteUrl r:id="rId2"/>',
        '<xxl21:absoluteUrl r:id="rId2"><xxl21:unknown/></xxl21:absoluteUrl>',
        '<xxl21:relativeUrl r:id="rId2"><other xmlns="urn:other"/></xxl21:relativeUrl>',
    ])('拒绝不合法的替代 URL 声明 %s', (children) => {
        expectExtLinkError(
            externalBookXml(`<xxl21:alternateUrls>${children}</xxl21:alternateUrls>`),
        );
    });

    it('resolves Workbook.parts.externalLinks() in <externalReferences> order and fails fast on invalid input', () => {
        expectExtLinkError(`<notExtLink xmlns="${SPREADSHEET_NS}"/>`);
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"/><ddeLink ddeService="a" ddeTopic="b"/></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><extLst/><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"/></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_STRICT_NS}"><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"/></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"><sheetNames/></externalBook></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"><definedNames/><sheetNames><sheetName val="S1"/></sheetNames></externalBook></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"><sheetDataSet><sheetData sheetId="0"><row r="0"/></sheetData></sheetDataSet></externalBook></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="bad"/></row></sheetData></sheetDataSet></externalBook></externalLink>`,
            'INVALID_CELL_REF',
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><ddeLink ddeService="a" ddeTopic="b"><ddeItems><ddeItem><values><value/></values></ddeItem></ddeItems></ddeLink></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><externalBook xmlns:r="${OFFICE_REL_NS}" r:id="rId1"><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t=" n "/></row></sheetData></sheetDataSet></externalBook></externalLink>`,
        );
        expectExtLinkError(
            `<externalLink xmlns="${SPREADSHEET_NS}"><ddeLink ddeService="a" ddeTopic="b"><ddeItems><ddeItem><values><value t=" b "><val>1</val></value></values></ddeItem></ddeItems></ddeLink></externalLink>`,
        );

        const archive = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            '_rels/.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            ),
            'xl/workbook.xml': strToU8(
                `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheets/><externalReferences><externalReference r:id="rId2"/><externalReference r:id="rId2"/></externalReferences></workbook>`,
            ),
            'xl/_rels/workbook.xml.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId2" Type="${OFFICE_REL_STRICT_NS}/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>`,
            ),
            'xl/externalLinks/externalLink1.xml': strToU8(
                `<externalLink xmlns="${SPREADSHEET_STRICT_NS}"><externalBook xmlns:r="${OFFICE_REL_STRICT_NS}" r:id="rId1"><sheetNames><sheetName val="Data"/></sheetNames></externalBook></externalLink>`,
            ),
        });
        const wb = openWorkbook(archive);
        const links = wb.parts.externalLinks();
        expect(links).toHaveLength(2);
        expect(links[0]).toBe(links[1]);
        expect(links[0]?.externalBook?.sheetNames).toEqual([{ val: 'Data' }]);
        expect(wb.parts.externalLinks()).toBe(links);

        const brokenWb = openWorkbook(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                ),
                '_rels/.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                ),
                'xl/workbook.xml': strToU8(
                    `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/><externalReferences><externalReference r:id="rId9"/></externalReferences></workbook>`,
                ),
            }),
        );
        expect(() => brokenWb.parts.externalLinks()).toThrow(XlsxError);
    });
});
