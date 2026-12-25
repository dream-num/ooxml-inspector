import { describe, expect, it } from 'vitest';
import { type BodyBlock, openDocument } from '../../src/index.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

describe('正文段落与行内内容', () => {
    it.each([
        [word, office, strictOffice],
        [strictWord, strictOffice, office],
    ] as const)('在 %s 主文档内读取直属段落，保留表格与绘图，保留内容控件', (ns, type, other) => {
        const xml = documentXml(
            `<w:body>
            <w:p><w:pPr><w:keepNext/><w:ind w:start="-1cm"/><w:jc w:val="end"/><w:sectPr/></w:pPr>
                <w:bookmarkStart w:id="7" w:name="Here"/>
                <w:r><w:rPr><w:b w:val="0"/><w:sz w:val="12pt"/></w:rPr>
                    <w:t xml:space="preserve"> A </w:t><w:drawing/><w:tab/><w:br/><w:cr/><w:sym w:char="F061"/>
                </w:r>
            </w:p>
            <w:tbl><w:tblPr/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
            <w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>
            <w:p><w:bookmarkEnd w:id="7"/>
                <w:hyperlink bad:id="other" rel:id="rId1" w:anchor="Here">
                    <w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>
                </w:hyperlink>
                <w:hyperlink bad:id="other" id="other"/>
                <w:r><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>
            </w:p><w:sectPr/>
        </w:body>`,
            `xmlns:rel="${type.slice(0, -'/officeDocument'.length)}" xmlns:bad="${other.slice(0, -'/officeDocument'.length)}"`,
            ns,
        );
        const doc = openDocument(
            makePackage({
                xml,
                path: 'custom/doc.xml',
                relationships: `<Relationship Id="doc" Type="${type}" Target="custom/doc.xml"/>`,
            }),
        );
        const blocks: readonly BodyBlock[] | undefined = doc.parts.document.body?.blocks;
        expect(blocks).toMatchObject([
            {
                type: 'paragraph',
                paragraph: {
                    pPr: { keepNext: true, ind: { start: '-1cm' }, jc: 'end' },
                    content: [
                        { type: 'bookmarkStart', id: 7, name: 'Here' },
                        {
                            type: 'run',
                            run: {
                                rPr: { b: false, sz: '12pt' },
                                content: [
                                    { type: 'text', text: ' A ', preserveSpace: true },
                                    { type: 'drawing', drawing: { items: [] } },
                                    { type: 'tab' },
                                    { type: 'break' },
                                    { type: 'carriageReturn' },
                                    { type: 'symbol', char: 'F061' },
                                ],
                            },
                        },
                    ],
                },
            },
            { type: 'table', table: { rows: [{ cells: [{ blocks: [{ type: 'paragraph' }] }] }] } },
            { type: 'sdt', sdtContent: [{ type: 'paragraph' }] },
            {
                type: 'paragraph',
                paragraph: {
                    content: [
                        { type: 'bookmarkEnd', id: 7 },
                        {
                            type: 'hyperlink',
                            rId: 'rId1',
                            anchor: 'Here',
                            content: [
                                {
                                    type: 'simpleField',
                                    instr: ' PAGE ',
                                    content: [
                                        {
                                            type: 'run',
                                            run: { content: [{ type: 'text', text: '1' }] },
                                        },
                                    ],
                                },
                            ],
                        },
                        { type: 'hyperlink', rId: undefined },
                        {
                            type: 'run',
                            run: {
                                content: [
                                    { type: 'fieldChar', fldCharType: 'begin' },
                                    { type: 'instrText', text: ' DATE ', preserveSpace: true },
                                ],
                            },
                        },
                    ],
                },
            },
        ]);
        expect(doc.diagnostics()).toEqual([]);
        expect(doc.xmlDocument().findFirst('drawing', ns)?.rawStr()).toBe('<w:drawing/>');
        expect(doc.xmlDocument().findFirst('tbl', ns)?.rawStr()).toContain('<w:tc><w:p/></w:tc>');
    });

    it('w:tabs 仅含 mc:AlternateContent 时正常打开并由 XML Tree 保留分支', () => {
        const bytes = makePackage({
            xml: `<?xml version="1.0" encoding="UTF-8"?>
            <w:document xmlns:w="${word}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
              <w:body>
                <w:p>
                  <w:pPr>
                    <w:tabs>
                      <mc:AlternateContent>
                        <mc:Choice Requires="w14"><w:tab w:val="center" w:pos="720"/></mc:Choice>
                        <mc:Fallback><w:tab w:val="center" w:pos="360"/></mc:Fallback>
                      </mc:AlternateContent>
                    </w:tabs>
                  </w:pPr>
                </w:p>
              </w:body>
            </w:document>`,
        });
        const doc = openDocument(bytes);
        expect(doc.parts.document.body?.blocks).toEqual([
            { type: 'paragraph', paragraph: { pPr: { tabs: [] }, content: [] } },
        ]);
        expect(
            doc
                .xmlDocument()
                .findFirst(
                    'AlternateContent',
                    'http://schemas.openxmlformats.org/markup-compatibility/2006',
                )
                ?.rawStr(),
        ).toContain('w:pos="720"');
    });

    it.each([
        '<w:r><w:t/><w:rPr/></w:r>',
        '<w:r/><w:pPr/>',
        '<w:bookmarkStart w:id="1"/>',
        '<w:r><w:fldChar/></w:r>',
    ])('打开主文档即报告实际 Part 路径 %s', (children) => {
        const bytes = makePackage({
            path: 'custom/main.xml',
            xml: documentXml(`<w:body><w:p>${children}</w:p></w:body>`),
        });
        expect(() => openDocument(bytes)).toThrowError(
            expect.objectContaining({
                name: 'DocxError',
                code: 'INVALID_DOCUMENT',
                path: '/custom/main.xml',
            }),
        );
    });
});
