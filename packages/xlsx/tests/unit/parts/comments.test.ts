import { openPackage } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { DrawingMlError, openWorkbook } from '../../../src/index.js';
import { parseCommentsPart } from '../../../src/parts/comments/index.js';
import { XDR_NS, XDR_STRICT_NS } from '../../../src/parts/shared/drawing-marker.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XR_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';

function makeCommentsPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/comments1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/comments1.xml');
    if (part === undefined) {
        throw new Error('missing comments part');
    }
    return part;
}

function expectCommentsError(xml: string, code: string): void {
    try {
        parseCommentsPart(makeCommentsPart(xml));
        expect.unreachable(`expected ${code} for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect(err).toMatchObject({ code, path: '/xl/comments1.xml' });
    }
}

describe('parts/comments (parseCommentsPart & FWorksheet.commentsPart)', () => {
    it('faithfully parses <comments>, ST_Xstring authors, rich-text <text>, guid, shapeId, and xmlDocument()', () => {
        const part = makeCommentsPart(
            `<comments xmlns="${SPREADSHEET_STRICT_NS}">
                <authors>
                    <author>Alice_x0020_B</author>
                    <author>Bob</author>
                </authors>
                <commentList>
                    <comment ref="a1" authorId="0" guid="{12345678-ABCD-1234-ABCD-1234567890AB}" shapeId="0">
                        <text><t>Plain_x000D_note</t></text>
                    </comment>
                    <comment ref="B2" authorId="1">
                        <text><r><rPr><b/></rPr><t>Bold </t></r><r><t>text</t></r><rPh sb="0" eb="1"><t>skip</t></rPh></text>
                    </comment>
                </commentList>
            </comments>`,
        );

        const parsed = parseCommentsPart(part);
        expect(parsed.path).toBe('/xl/comments1.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed.authors).toEqual(['Alice B', 'Bob']);
        expect(parsed.commentList[0]).toHaveProperty('commentPr', undefined);
        expect(parsed.commentList).toEqual([
            {
                ref: 'a1',
                authorId: 0,
                guid: '{12345678-ABCD-1234-ABCD-1234567890AB}',
                shapeId: 0,
                text: { t: 'Plain\rnote', r: [], rPh: [], phoneticPr: undefined },
            },
            {
                ref: 'B2',
                authorId: 1,
                guid: undefined,
                shapeId: undefined,
                text: {
                    t: undefined,
                    r: [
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
                            t: 'Bold ',
                        },
                        { rPr: undefined, t: 'text' },
                    ],
                    rPh: [{ sb: 0, eb: 1, t: 'skip' }],
                    phoneticPr: undefined,
                },
            },
        ]);

        const raw = parsed.xmlDocument();
        expect(raw.root.name).toBe('comments');
        expect(parsed.xmlDocument()).toBe(raw);
    });

    it('独立读取批注的 xr:uid、guid 和 shapeId，允许多条批注使用相同的修订标识', () => {
        const uid = '{12345678-ABCD-1234-ABCD-1234567890AB}';
        const guid = '{87654321-DCBA-4321-DCBA-0987654321BA}';
        const part = makeCommentsPart(`<comments xmlns="${SPREADSHEET_NS}" xmlns:xr="${XR_NS}">
            <authors><author>A</author></authors>
            <commentList>
                <comment ref="A1" authorId="0" xr:uid=" &#x9;${uid}&#xD;&#xA;" guid="${guid}" shapeId="7"><text/></comment>
                <comment ref="B2" authorId="0" xr:uid="${uid}"><text/></comment>
                <comment ref="C3" authorId="0" guid="${guid}" shapeId="0"><text/></comment>
                <comment ref="D4" authorId="0" xmlns:xr="urn:other" xr:uid="ignored" uid="ignored"><text/></comment>
            </commentList>
        </comments>`);
        expect(parseCommentsPart(part).commentList).toMatchObject([
            { uid, guid, shapeId: 7 },
            { uid, guid: undefined, shapeId: undefined },
            { uid: undefined, guid, shapeId: 0 },
            { uid: undefined },
        ]);
    });

    it.each(['not-a-guid', '{12345678-abcd-1234-ABCD-1234567890AB}'])(
        '拒绝不符合 ST_Guid 的批注修订标识 %s',
        (uid) => {
            expectCommentsError(
                `<comments xmlns="${SPREADSHEET_NS}" xmlns:xr="${XR_NS}">
                    <authors><author>A</author></authors>
                    <commentList><comment ref="A1" authorId="0" xr:uid="${uid}"><text/></comment></commentList>
                </comments>`,
                'INVALID_COMMENTS',
            );
        },
    );

    it('保留无法指向作者的合法无符号索引', () => {
        const part = parseCommentsPart(
            makeCommentsPart(
                `<comments xmlns="${SPREADSHEET_NS}"><authors/><commentList><comment ref="A1" authorId="0"><text><t>x</t></text></comment></commentList></comments>`,
            ),
        );
        expect(part.commentList[0]?.authorId).toBe(0);
    });

    it('rejects malformed <comments> XML, missing targets, and multiple comments relationships', () => {
        expectCommentsError(`<notComments xmlns="${SPREADSHEET_NS}"/>`, 'INVALID_COMMENTS');
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><commentList/></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors/></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><commentList/><authors/></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author></authors><commentList><comment ref="bad" authorId="0"><text><t>x</t></text></comment></commentList></comments>`,
            'INVALID_CELL_REF',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author></authors><commentList><comment ref="A1:B2" authorId="0"><text><t>x</t></text></comment></commentList></comments>`,
            'INVALID_CELL_REF',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author><author>A</author></authors><commentList/></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author></authors><commentList><comment ref="A1" authorId="-1"><text><t>x</t></text></comment></commentList></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author></authors><commentList><comment ref="A1"><text><t>x</t></text></comment></commentList></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author></authors><commentList><comment ref="A1" authorId="0" guid="not-a-guid"><text><t>x</t></text></comment></commentList></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author></authors><commentList><comment ref="A1" authorId="0" guid="{12345678-abcd-1234-abcd-1234567890ab}"><text><t>x</t></text></comment></commentList></comments>`,
            'INVALID_COMMENTS',
        );
        expectCommentsError(
            `<comments xmlns="${SPREADSHEET_NS}"><authors><author>A</author></authors><commentList><comment ref="A1" authorId="0"/></commentList></comments>`,
            'INVALID_COMMENTS',
        );

        const missingZip = zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            '_rels/.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            ),
            'xl/workbook.xml': strToU8(
                `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" r:id="rId2"/></sheets></workbook>`,
            ),
            'xl/_rels/workbook.xml.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
            ),
            'xl/worksheets/sheet1.xml': strToU8(
                `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
            ),
            'xl/worksheets/sheet2.xml': strToU8(
                `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
            ),
            'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/comments" Target="../comments-missing.xml"/></Relationships>`,
            ),
            'xl/worksheets/_rels/sheet2.xml.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/comments" Target="../c1.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/comments" Target="../c2.xml"/></Relationships>`,
            ),
        });
        const wb = openWorkbook(missingZip);
        for (const name of ['S1', 'S2']) {
            try {
                wb.worksheet(name)?.parts.comments();
                expect.unreachable(`expected INVALID_COMMENTS for ${name}`);
            } catch (err) {
                expect(err).toBeInstanceOf(XlsxError);
                expect((err as XlsxError).code).toBe('INVALID_COMMENTS');
            }
        }
    });
});

it('传统批注从根元素继承 xml:space，覆盖范围限于当前子树', () => {
    const part = makeCommentsPart(`<comments xmlns="${SPREADSHEET_NS}" xml:space="preserve">
        <authors><author>A</author></authors>
        <commentList>
            <comment ref="A1" authorId="0" xml:space="default"><text><t> A </t></text></comment>
            <comment ref="B1" authorId="0"><text><r><t> B </t></r></text></comment>
        </commentList>
    </comments>`);
    const [first, second] = parseCommentsPart(part).commentList;
    expect(first?.text).toMatchObject({ t: ' A ', preserveSpace: false });
    expect(second?.text.r[0]).toMatchObject({ t: ' B ', preserveSpace: true });
});

describe('传统批注属性与锚点', () => {
    function comments(body: string, ns = SPREADSHEET_NS, xdr = XDR_NS) {
        return `<comments xmlns="${ns}" xmlns:xdr="${xdr}" xmlns:xr="${XR_NS}"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
            <authors><author>A</author></authors>
            <commentList><comment ref="A1" authorId="0">${body}</comment></commentList>
        </comments>`;
    }

    function marker(name: string, col: number) {
        return `<${name}><xdr:col>${col}</xdr:col><xdr:colOff>12</xdr:colOff>
            <xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></${name}>`;
    }

    const from = marker('from', 2);
    const to = marker('to', 4);
    const anchor = `<anchor>${from}${to}</anchor>`;
    const minimal = `<commentPr>${anchor}</commentPr>`;

    it.each([
        ['Transitional SpreadsheetML', SPREADSHEET_NS, XDR_NS, ''],
        ['Transitional xdr', SPREADSHEET_NS, XDR_NS, 'xdr:'],
        ['Strict SpreadsheetML', SPREADSHEET_STRICT_NS, XDR_STRICT_NS, ''],
        ['Strict xdr', SPREADSHEET_STRICT_NS, XDR_STRICT_NS, 'xdr:'],
    ] as const)('读取 %s 端点和全部批注属性', (_, ns, xdr, prefix) => {
        const xml = comments(
            `<text/><commentPr mc:Ignorable="xr" locked=" &#x9;0 " defaultSize="true" print="1"
                disabled="false" uiObject="1" autoFill="0" autoLine="1" altText="图_x000D_示"
                textHAlign="distributed" textVAlign="bottom" lockText="false" justLastX="1"
                autoScale="true" rowHidden="1" colHidden="0">
                <anchor moveWithCells=" true&#xA;" sizeWithCells="0" z-order=" 2 " xr:uid="ignored">
                    ${marker(`${prefix}from`, 2)}${marker(`${prefix}to`, 4)}
                </anchor>
            </commentPr>`,
            ns,
            xdr,
        );
        const namespace = prefix ? xdr : ns;
        expect(parseCommentsPart(makeCommentsPart(xml)).commentList[0]?.commentPr).toStrictEqual({
            locked: false,
            defaultSize: true,
            print: true,
            disabled: false,
            uiObject: true,
            autoFill: false,
            autoLine: true,
            altText: '图\r示',
            textHAlign: 'distributed',
            textVAlign: 'bottom',
            lockText: false,
            justLastX: true,
            autoScale: true,
            rowHidden: true,
            colHidden: false,
            anchor: {
                moveWithCells: true,
                sizeWithCells: false,
                zOrder: 2,
                from: { namespace, col: 2, colOff: 12, row: 3, rowOff: 0 },
                to: { namespace, col: 4, colOff: 12, row: 3, rowOff: 0 },
            },
        });
    });

    it('省略属性时不补默认值', () => {
        const part = makeCommentsPart(comments(`<text/>${minimal}`));
        expect(parseCommentsPart(part).commentList[0]?.commentPr).toStrictEqual({
            locked: undefined,
            defaultSize: undefined,
            print: undefined,
            disabled: undefined,
            uiObject: undefined,
            autoFill: undefined,
            autoLine: undefined,
            altText: undefined,
            textHAlign: undefined,
            textVAlign: undefined,
            lockText: undefined,
            justLastX: undefined,
            autoScale: undefined,
            rowHidden: undefined,
            colHidden: undefined,
            anchor: {
                moveWithCells: undefined,
                sizeWithCells: undefined,
                zOrder: undefined,
                from: { namespace: SPREADSHEET_NS, col: 2, colOff: 12, row: 3, rowOff: 0 },
                to: { namespace: SPREADSHEET_NS, col: 4, colOff: 12, row: 3, rowOff: 0 },
            },
        });
    });

    it('保留显式空替代文本、度量串偏移和各端点自己的命名空间', () => {
        const xml = comments(
            `<text/><commentPr altText=""><anchor>
                <from><xdr:col>2</xdr:col><xdr:colOff>-2pt</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>1.5cm</xdr:rowOff></from>
                ${marker('xdr:to', 4)}
            </anchor></commentPr>`,
        );
        expect(parseCommentsPart(makeCommentsPart(xml)).commentList[0]?.commentPr).toMatchObject({
            altText: '',
            anchor: {
                from: {
                    namespace: SPREADSHEET_NS,
                    col: 2,
                    colOff: '-2pt',
                    row: 3,
                    rowOff: '1.5cm',
                },
                to: { namespace: XDR_NS },
            },
        });
    });

    it.each([
        ['缺少锚点', '<commentPr locked="0"/>'],
        ['重复锚点', `<commentPr>${anchor}${anchor}</commentPr>`],
        ['意外子元素', `<commentPr>${anchor}<other/></commentPr>`],
        ['缺少起点', `<commentPr><anchor>${to}</anchor></commentPr>`],
        ['缺少终点', `<commentPr><anchor>${from}</anchor></commentPr>`],
        ['端点倒序', `<commentPr><anchor>${to}${from}</anchor></commentPr>`],
        ['重复起点', `<commentPr><anchor>${from}${from}${to}</anchor></commentPr>`],
        ['重复终点', `<commentPr><anchor>${from}${to}${to}</anchor></commentPr>`],
        [
            '混用 commentPr 命名空间',
            `<commentPr xmlns="${SPREADSHEET_STRICT_NS}" xmlns:xdr="${XDR_STRICT_NS}">${anchor}</commentPr>`,
        ],
        [
            '混用 anchor 命名空间',
            minimal.replace(
                '<anchor>',
                `<anchor xmlns="${SPREADSHEET_STRICT_NS}" xmlns:xdr="${XDR_STRICT_NS}">`,
            ),
        ],
        ['混用起点命名空间', minimal.replace('<from>', `<from xmlns="${SPREADSHEET_STRICT_NS}">`)],
        ['混用终点命名空间', minimal.replace('<to>', `<to xmlns="${XDR_STRICT_NS}">`)],
        ['混用坐标命名空间', minimal.replace('<from>', `<from xmlns:xdr="${XDR_STRICT_NS}">`)],
        [
            '合法坐标之外的异版坐标',
            minimal.replace('</from>', `<row xmlns="${XDR_STRICT_NS}">7</row></from>`),
        ],
        ['负列索引', minimal.replace('>2<', '>-1<')],
        ['布尔值非法', `<commentPr autoScale="yes">${anchor}</commentPr>`],
        ['uiObject 非法', `<commentPr uiObject="2">${anchor}</commentPr>`],
        ['rowHidden 非法', `<commentPr rowHidden="yes">${anchor}</commentPr>`],
        ['colHidden 非法', `<commentPr colHidden="">${anchor}</commentPr>`],
        ['非 XML 空白', `<commentPr locked="&#xA0;1">${anchor}</commentPr>`],
        ['移动标志非法', minimal.replace('<anchor>', '<anchor moveWithCells="2">')],
        ['缩放标志非法', minimal.replace('<anchor>', '<anchor sizeWithCells="">')],
        ['z-order 为负数', minimal.replace('<anchor>', '<anchor z-order="-1">')],
        ['z-order 越界', minimal.replace('<anchor>', '<anchor z-order="4294967296">')],
        ['水平对齐非法', `<commentPr textHAlign="top">${anchor}</commentPr>`],
        ['水平对齐含空白', `<commentPr textHAlign=" center ">${anchor}</commentPr>`],
        ['垂直对齐非法', `<commentPr textVAlign="left">${anchor}</commentPr>`],
        ['垂直对齐含空白', `<commentPr textVAlign=" top ">${anchor}</commentPr>`],
        ['重复 commentPr', minimal + minimal],
    ])('拒绝%s', (_, properties) => {
        expectCommentsError(comments(`<text/>${properties}`), 'INVALID_COMMENTS');
    });

    it('拒绝在正文前声明 commentPr', () => {
        expectCommentsError(comments(`${minimal}<text/>`), 'INVALID_COMMENTS');
    });

    it('拒绝在 Strict 批注中使用 Transitional 的绘图端点', () => {
        const body = `<text/><commentPr><anchor>${marker('xdr:from', 2)}${marker('xdr:to', 4)}</anchor></commentPr>`;
        expectCommentsError(comments(body, SPREADSHEET_STRICT_NS, XDR_NS), 'INVALID_COMMENTS');
    });

    it('坐标偏移非法时保留 DrawingMlError 原因', () => {
        const xml = comments(`<text/>${minimal.replace('>12<', '>invalid<')}`);
        expect(() => parseCommentsPart(makeCommentsPart(xml))).toThrow(
            expect.objectContaining({
                code: 'INVALID_COMMENTS',
                path: '/xl/comments1.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });

    it('原样透出端点内的 XML 语法错误', () => {
        const xml = comments(`<text/>${minimal.replace('</xdr:row>', '</xdr:col>')}`);
        expect(() => parseCommentsPart(makeCommentsPart(xml))).toThrow(XmlError);
    });
});
