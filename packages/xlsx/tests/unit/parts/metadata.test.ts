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
import { parseMetadataPart } from '../../../src/parts/metadata/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function makeMetadataPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/metadata.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/metadata.xml');
    if (part === undefined) {
        throw new Error('missing metadata part');
    }
    return part;
}

function expectMetadataError(xml: string): void {
    try {
        parseMetadataPart(makeMetadataPart(xml));
        expect.unreachable(`expected INVALID_METADATA for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe('INVALID_METADATA');
    }
}

describe('parts/metadata (parseMetadataPart & FWorkbook.parts.metadata)', () => {
    it('faithfully parses metadataTypes, metadataStrings, futureMetadata, cellMetadata, valueMetadata, and xmlDocument()', () => {
        const part = makeMetadataPart(
            `<metadata xmlns="${SPREADSHEET_STRICT_NS}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" xmlns:ex="urn:example:ext">
                <metadataTypes count="1">
                    <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" cellMeta="1" assign="0"/>
                </metadataTypes>
                <metadataStrings count="1">
                    <s v="Label_x0020_1"/>
                </metadataStrings>
                <futureMetadata name="XLDAPR" count="1">
                    <bk>
                        <extLst>
                            <ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">
                                <xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>
                            </ext>
                            <ext uri="{00000000-0000-0000-0000-000000000000}">
                                <ex:payload flag="yes"/>
                            </ext>
                        </extLst>
                    </bk>
                    <extLst><ext uri="{11111111-1111-1111-1111-111111111111}"><ex:fm/></ext></extLst>
                </futureMetadata>
                <cellMetadata count="1">
                    <bk><rc t="1" v="0"/></bk>
                </cellMetadata>
                <valueMetadata count="1">
                    <bk><rc t="1" v="0"/></bk>
                </valueMetadata>
                <extLst><ext uri="{22222222-2222-2222-2222-222222222222}"><ex:root/></ext></extLst>
            </metadata>`,
        );

        const parsed = parseMetadataPart(part);
        expect(parsed.path).toBe('/xl/metadata.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed.metadataTypes).toEqual([
            {
                name: 'XLDAPR',
                minSupportedVersion: 120000,
                ghostRow: undefined,
                ghostCol: undefined,
                edit: undefined,
                delete: undefined,
                copy: true,
                pasteAll: true,
                pasteFormulas: undefined,
                pasteValues: undefined,
                pasteFormats: undefined,
                pasteComments: undefined,
                pasteDataValidation: undefined,
                pasteBorders: undefined,
                pasteColWidths: undefined,
                pasteNumberFormats: undefined,
                merge: undefined,
                splitFirst: undefined,
                splitAll: undefined,
                rowColShift: undefined,
                clearAll: undefined,
                clearFormats: undefined,
                clearContents: undefined,
                clearComments: undefined,
                assign: false,
                coerce: undefined,
                adjust: undefined,
                cellMeta: true,
            },
        ]);
        expect(parsed.metadataStrings).toEqual(['Label 1']);
        expect(parsed.futureMetadata).toHaveLength(1);
        const fm = parsed.futureMetadata[0];
        expect(fm?.name).toBe('XLDAPR');
        expect(fm?.count).toBe(1);
        expect(fm?.bk).toHaveLength(1);
        expect(fm?.bk[0]?.extLst).toHaveLength(2);
        expect(fm?.bk[0]?.extLst[0]).toEqual({
            type: 'dynamicArrayProperties',
            uri: '{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}',
            fDynamic: true,
            fCollapsed: false,
        });
        const unknownBkExt = fm?.bk[0]?.extLst[1];
        expect(unknownBkExt?.type).toBe('unknown');
        if (unknownBkExt?.type === 'unknown') {
            expect(unknownBkExt.uri).toBe('{00000000-0000-0000-0000-000000000000}');
            expect(unknownBkExt.node.child('payload', 'urn:example:ext')?.attr('flag')).toBe('yes');
        }
        expect(fm?.extLst).toHaveLength(1);
        expect(fm?.extLst[0]?.uri).toBe('{11111111-1111-1111-1111-111111111111}');
        expect(fm?.extLst[0]?.node.child('fm', 'urn:example:ext')).toBeDefined();
        expect(parsed.extLst).toHaveLength(1);
        expect(parsed.extLst[0]?.uri).toBe('{22222222-2222-2222-2222-222222222222}');
        expect(parsed.extLst[0]?.node.child('root', 'urn:example:ext')).toBeDefined();
        expect(parsed.cellMetadata).toEqual([{ rc: [{ t: 1, v: 0 }] }]);
        expect(parsed.valueMetadata).toEqual([{ rc: [{ t: 1, v: 0 }] }]);

        const doc = parsed.xmlDocument();
        expect(doc.root.name).toBe('metadata');
        expect(parsed.xmlDocument()).toBe(doc);
    });

    it('rejects malformed metadata XML, out-of-order sections, and invalid workbook sheetMetadata relationships', () => {
        expectMetadataError(`<notMetadata xmlns="${SPREADSHEET_NS}"/>`);
        expectMetadataError(`<metadata xmlns="${SPREADSHEET_NS}"><metadataTypes/></metadata>`);
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><metadataTypes><metadataType name="X"/></metadataTypes></metadata>`,
        );
        expectMetadataError(`<metadata xmlns="${SPREADSHEET_NS}"><metadataStrings/></metadata>`);
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><metadataStrings><s/></metadataStrings></metadata>`,
        );
        expectMetadataError(`<metadata xmlns="${SPREADSHEET_NS}"><futureMetadata/></metadata>`);
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><cellMetadata><bk/></cellMetadata></metadata>`,
        );
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><cellMetadata><bk><rc t="0" v="0"/></bk></cellMetadata></metadata>`,
        );
        expectMetadataError(`<metadata xmlns="${SPREADSHEET_NS}"><mdxMetadata/></metadata>`);
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><mdxMetadata count="-1"><mdx/></mdxMetadata></metadata>`,
        );
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><cellMetadata><bk><rc t="1"/></bk></cellMetadata></metadata>`,
        );
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><valueMetadata><bk><rc t="1" v="0"/></bk></valueMetadata><cellMetadata><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`,
        );
        // Invalid dynamicArrayProperties extension payloads
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><futureMetadata name="XLDAPR"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><x/></ext></extLst></bk></futureMetadata></metadata>`,
        );
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><futureMetadata name="XLDAPR"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"/></extLst></bk></futureMetadata></metadata>`,
        );
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><futureMetadata name="XLDAPR"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="maybe"/></ext></extLst></bk></futureMetadata></metadata>`,
        );
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><futureMetadata name="XLDAPR"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1"/><xda:dynamicArrayProperties fDynamic="0"/></ext></extLst></bk></futureMetadata></metadata>`,
        );
        expectMetadataError(
            `<metadata xmlns="${SPREADSHEET_NS}"><extLst><bad/></extLst></metadata>`,
        );
        expectMetadataError(`<metadata xmlns="${SPREADSHEET_NS}"><extLst/><extLst/></metadata>`);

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
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/sheetMetadata" Target="missing-metadata.xml"/></Relationships>`,
            ),
        });
        const wb = openWorkbook(archive);
        try {
            wb.parts.metadata();
            expect.unreachable('expected INVALID_METADATA');
        } catch (err) {
            expect(err).toBeInstanceOf(XlsxError);
            expect((err as XlsxError).code).toBe('INVALID_METADATA');
        }
    });
});
