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
import { parseCommentsPart } from '../../../src/parts/comments/index.js';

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
        expect((err as XlsxError).code).toBe(code);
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
