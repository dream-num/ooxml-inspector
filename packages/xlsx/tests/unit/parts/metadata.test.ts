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
            extLst: [],
        });
        const unknownBkExt = fm?.bk[0]?.extLst[1];
        expect(unknownBkExt?.type).toBe('unknown');
        if (unknownBkExt?.type === 'unknown') {
            expect(unknownBkExt.uri).toBe('{00000000-0000-0000-0000-000000000000}');
            expect(unknownBkExt.node.child('payload', 'urn:example:ext')?.attr('flag')).toBe('yes');
        }
        expect(fm?.extLst).toHaveLength(1);
        expect(fm?.extLst[0]?.uri).toBe('{11111111-1111-1111-1111-111111111111}');
        const entry = fm?.extLst[0];
        if (entry?.type !== 'unknown') throw new Error('Expected unknown extension');
        expect(entry.node.child('fm', 'urn:example:ext')).toBeDefined();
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

describe('富值索引和 MDX 记录', () => {
    const uri = '{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}';
    const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
    const wrap = (body: string, main = SPREADSHEET_NS) =>
        `<metadata xmlns="${main}" xmlns:d="${ns}">${body}</metadata>`;
    const rich = (body: string) => `<extLst><ext uri="${uri}">${body}</ext></extLst>`;
    const mdx = (body: string) => `<mdx n="0" f="s">${body}</mdx>`;
    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '保留动态数组属性内部的扩展，拒绝重复列表 %s',
        (main) => {
            const xml = (body: string) => {
                const ext = `<extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"><xda:dynamicArrayProperties xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" fCollapsed="1">${body}</xda:dynamicArrayProperties></ext></extLst>`;
                return wrap(
                    `<futureMetadata name="XLDAPR"><bk>${ext}</bk>${ext}</futureMetadata>`,
                    main,
                );
            };
            const nested =
                '<xda:extLst><ext uri="other"><d:payload flag="yes"/></ext></xda:extLst>';
            const fm = parseMetadataPart(makeMetadataPart(xml(nested))).futureMetadata[0];
            for (const item of [fm?.extLst[0], fm?.bk[0]?.extLst[0]]) {
                if (item?.type !== 'dynamicArrayProperties')
                    throw new Error('Missing dynamicArrayProperties');
                expect(item.fCollapsed).toBe(true);
                expect(item.extLst[0]?.uri).toBe('other');
                expect(item.extLst[0]?.node.child('payload', ns)?.attr('flag')).toBe('yes');
            }
            const other = main === SPREADSHEET_NS ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
            for (const name of ['ext', 'bad']) {
                const body = `<xda:extLst><${name} xmlns="${other}" uri="foreign"/></xda:extLst>`;
                const parsed = parseMetadataPart(makeMetadataPart(xml(body)));
                expect(parsed.futureMetadata[0]?.extLst[0]).toMatchObject({
                    type: 'dynamicArrayProperties',
                    extLst: [],
                });
            }
            expectMetadataError(xml(nested + nested));
        },
    );
    it('不展开 MDX 及富值索引内非常规位置的 MCE，保留原始 XML', () => {
        const vendor =
            'xmlns:v="urn:vendor" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="v"';
        const alt =
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="d"><d:rvb i="9"/></mc:Choice></mc:AlternateContent>';
        const xml =
            wrap(`<mdxMetadata><mdx n="0" f="p"><p n="1" np="2" ${vendor}>${alt}<v:custom/></p></mdx><mdx n="0" f="m"><t><n x="2" ${vendor}>${alt}<v:custom/></n></t></mdx></mdxMetadata>
            <futureMetadata name="XLRICHVALUE"><bk>${rich(`<d:rvb i="1" ${vendor}>${alt}<v:custom/></d:rvb>`)}</bk></futureMetadata>`);
        const m = parseMetadataPart(makeMetadataPart(xml));
        expect(m.mdxMetadata?.mdx).toMatchObject([
            { value: { type: 'p', np: 2 } },
            { value: { type: 't', n: [{ x: 2 }] } },
        ]);
        expect(m.futureMetadata[0]?.bk[0]?.extLst).toMatchObject([{ type: 'rvb', i: 1 }]);
        expect(m.xmlDocument().findFirst('AlternateContent')).toBeDefined();
        expect(m.xmlDocument().findFirst('custom')).toBeDefined();
    });
    it('容器上的动态数组扩展与块声明分开，根扩展仍保留 XML', () => {
        const dyn =
            '<extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"><dynamicArrayProperties xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" fDynamic="0"/></ext></extLst>';
        const meta = parseMetadataPart(
            makeMetadataPart(
                wrap(
                    `<futureMetadata name="XLDAPR">${dyn}</futureMetadata>${rich('<d:rvb i="1"/>')}`,
                ),
            ),
        );
        expect(meta.futureMetadata[0]).toMatchObject({
            bk: [],
            extLst: [{ type: 'dynamicArrayProperties', fDynamic: false, fCollapsed: undefined }],
        });
        expect(meta.extLst[0]?.type).toBe('unknown');
        expectMetadataError(
            wrap(`<futureMetadata name="XLRICHVALUE">${rich('<d:rvb/>')}</futureMetadata>`),
        );
    });
    it('省略计数，按主命名空间读取记录，保留独立的函数代码与子元素', () => {
        const record = '<mdx n="0" f="r"><t ct="en-US" si="1" fi="59"/></mdx>';
        const group = `<mdxMetadata>${record}</mdxMetadata>`;
        const meta = parseMetadataPart(
            makeMetadataPart(wrap(`<mdxMetadata xmlns="${SPREADSHEET_STRICT_NS}"/>${group}`)),
        );
        expect(meta.mdxMetadata).toMatchObject({
            count: undefined,
            mdx: [{ n: 0, f: 'r', value: { type: 't', ct: 'en-US', si: 1, fi: 59 } }],
        });
        expectMetadataError(wrap(group + group));
        expectMetadataError(
            wrap(
                `<mdxMetadata><mdx n="1" f="c"><t xmlns="${SPREADSHEET_STRICT_NS}"/></mdx></mdxMetadata>`,
            ),
        );
    });
    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '分别保留容器和块上的扩展，按 URI 识别，%s',
        (main) => {
            const xml = wrap(
                `<futureMetadata name="XLRICHVALUE"><bk><extLst>
           <ext uri="unknown"><d:rvb i="1"/></ext>
           <ext uri="${uri}"><d:rvb i=" +000 "/></ext>
           </extLst></bk>${rich('<d:rvb i="4294967295"/>').replace(uri, uri.toUpperCase())}</futureMetadata>`,
                main,
            );
            const meta = parseMetadataPart(makeMetadataPart(xml));
            expect(meta.mdxMetadata).toBeUndefined();
            const first = meta.futureMetadata[0];
            expect(first?.bk[0]?.extLst).toMatchObject([
                { type: 'unknown', uri: 'unknown' },
                { type: 'rvb', uri, i: 0 },
            ]);
            expect(first?.extLst).toEqual([{ type: 'rvb', uri: uri.toUpperCase(), i: 4294967295 }]);
        },
    );

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '保留 MDX 四种记录、原始索引、格式和声明计数，%s',
        (main) => {
            const xml = wrap(
                `<mdxMetadata count="0">
            <mdx n="4294967295" f="m"><t c="4" ct="en_x002D_US" bc=" aAbB0011 " fc="FFAAbb00" b="0" st="1" i="true" u="false"><n x="2" s="1"/><n x="2"/></t></mdx>
            <mdx n="1" f="v"><t si="0" fi="59"/></mdx>
            ${mdx('<ms ns="1" c="0"/>')}
            ${mdx('<ms ns="3" o="ad"><n x="9" s="0"/></ms>')}
            <mdx n="2" f="p"><p n="5" np="0"/></mdx>
            <mdx n="3" f="k"><k n="2" np="9" p="w"/></mdx>
        </mdxMetadata>`,
                main,
            );
            const meta = parseMetadataPart(makeMetadataPart(xml));
            expect(meta.mdxMetadata).toMatchObject({
                count: 0,
                mdx: [
                    {
                        n: 4294967295,
                        f: 'm',
                        value: {
                            type: 't',
                            c: 4,
                            ct: 'en-US',
                            bc: 'aAbB0011',
                            fc: 'FFAAbb00',
                            b: false,
                            st: true,
                            i: true,
                            u: false,
                            n: [
                                { x: 2, s: true },
                                { x: 2, s: undefined },
                            ],
                        },
                    },
                    {
                        n: 1,
                        f: 'v',
                        value: { type: 't', si: 0, fi: 59, c: undefined, n: [], b: undefined },
                    },
                    { n: 0, f: 's', value: { type: 'ms', ns: 1, c: 0, o: undefined, n: [] } },
                    {
                        value: {
                            type: 'ms',
                            ns: 3,
                            o: 'ad',
                            c: undefined,
                            n: [{ x: 9, s: false }],
                        },
                    },
                    { value: { type: 'p', n: 5, np: 0 } },
                    { value: { type: 'k', n: 2, np: 9, p: 'w' } },
                ],
            });
        },
    );
    it.each([
        '',
        '<rvb i="0"/>',
        '<d:rvb/>',
        '<d:rvb i="-1"/>',
        '<d:rvb i="2.5"/>',
        '<d:rvb i="4294967296"/>',
        '<d:rvb i="0"><x/></d:rvb>',
        '<d:rvb i="1"/><d:rvb i="2"/>',
    ])('拒绝已知富值扩展中的无效声明 %#', (body) => {
        expectMetadataError(
            wrap(`<futureMetadata name="XLRICHVALUE"><bk>${rich(body)}</bk></futureMetadata>`),
        );
    });
    it.each([
        '<mdx f="s"><ms ns="0"/></mdx>',
        '<mdx n="0"><t/></mdx>',
        '<mdx n="1" f="x"><t/></mdx>',
        '<extra/>',
        ...[
            '',
            '<t/><ms ns="0"/>',
            '<bad/>',
            '<ms/>',
            '<ms ns="0" o="asc"/>',
            '<ms ns="0"><n/></ms>',
            '<ms ns="0"><n x="0" s="no"/></ms>',
            '<t c="-1"/>',
            '<t bc="ffff"/>',
            '<t fc="GG006600"/>',
            '<t b="yes"/>',
            '<t><n x="0"><n x="0"/></n></t>',
            '<t><bad/></t>',
            '<k n="1" np="2"/>',
            '<k n="1" np="2" p="x"/>',
            '<p np="2"/>',
            '<p n="1"/>',
            '<p n="1" np="2"><x/></p>',
        ].map(mdx),
    ])('拒绝非法 MDX 结构、属性和枚举 %#', (body) => {
        expectMetadataError(wrap(`<mdxMetadata>${body}</mdxMetadata>`));
    });
});
