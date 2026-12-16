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
            `<externalLink xmlns="${SPREADSHEET_NS}" xmlns:xxl21="http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021">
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
