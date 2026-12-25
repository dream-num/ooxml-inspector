import { describe, expect, it } from 'vitest';
import { type SectionProperties, type Table, openDocument } from '../../src/index.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

const path = 'custom/text.xml';
function openBody(body: string, ns = word) {
    const type = ns === strictWord ? strictOffice : office;
    return openDocument(
        makePackage({
            path,
            relationships: `<Relationship Id="doc" Type="${type}" Target="${path}"/>`,
            xml: documentXml(
                `<w:body>${body}</w:body>`,
                `xmlns:rel="${type.slice(0, -'/officeDocument'.length)}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`,
                ns,
            ),
        }),
    );
}

describe('主文档表格与分节', () => {
    it.each([word, strictWord])('在 %s 中保留正文块、单元格块与两处节属性', (ns) => {
        const doc = openBody(
            `<w:p><w:pPr><w:rPr/><w:sectPr>
            <w:headerReference w:type="default" rel:id="h"/><w:footerReference w:type="first" rel:id="f"/>
            <w:headerReference w:type="default" rel:id="h"/><w:titlePg/></w:sectPr></w:pPr></w:p>
            <w:tbl><w:tblPr/><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/></w:tcPr>
                <w:p/><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
                <w:tr><w:tc><w:p><w:r><w:t>内表</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>
            </w:tc></w:tr><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>
            <w:p/><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12000"/><w:cols w:num="2"/></w:sectPr>`,
            ns,
        );
        const body = doc.parts.document.body;
        expect(body?.blocks.map((b) => b.type)).toEqual(['paragraph', 'table', 'paragraph']);
        const first = body?.blocks[0];
        const second = body?.blocks[1];
        if (first?.type !== 'paragraph' || second?.type !== 'table')
            throw new Error('缺少节末段落或表格');
        const firstSection: SectionProperties | undefined = first.paragraph.pPr?.sectPr;
        expect(firstSection).toMatchObject({
            headerReferences: [
                { type: 'default', rId: 'h' },
                { type: 'default', rId: 'h' },
            ],
            footerReferences: [{ type: 'first', rId: 'f' }],
            titlePg: true,
        });
        const table: Table = second.table;
        expect(table.tblGrid).toBeUndefined();
        expect(table.rows.map((row) => row.cells[0]?.tcPr?.vMerge)).toStrictEqual([
            { val: 'restart' },
            { val: undefined },
        ]);
        const cell = table.rows[0]?.cells[0];
        expect(cell?.tcPr?.gridSpan).toBe(2);
        expect(cell?.blocks.map((b) => b.type)).toEqual(['paragraph', 'table', 'paragraph']);
        const inner = cell?.blocks[1];
        if (inner?.type !== 'table') throw new Error('缺少内表');
        expect(inner.table.tblGrid?.columns).toEqual([{ w: 2400 }]);
        expect(inner.table.rows[0]?.cells[0]?.blocks).toMatchObject([
            {
                type: 'paragraph',
                paragraph: {
                    content: [{ type: 'run', run: { content: [{ type: 'text', text: '内表' }] } }],
                },
            },
        ]);
        expect(body?.sectPr).toMatchObject({
            type: { val: 'continuous' },
            pgSz: { w: 12000 },
            cols: { num: 2 },
            headerReferences: [],
            footerReferences: [],
            titlePg: undefined,
        });
        expect(doc.diagnostics()).toEqual([]);
    });
    it('单元格仅有兼容分支时保留 XML，跳过分支内的非法内容', () => {
        const doc = openBody(
            '<w:tbl><w:tblPr/><w:tr><w:tc><mc:AlternateContent><mc:Fallback><w:tbl><w:tc/></w:tbl></mc:Fallback></mc:AlternateContent></w:tc></w:tr></w:tbl>',
        );
        expect(doc.parts.document.body?.blocks).toMatchObject([
            { type: 'table', table: { rows: [{ cells: [{ blocks: [] }] }] } },
        ]);
        expect(
            doc
                .xmlDocument()
                .findFirst(
                    'Fallback',
                    'http://schemas.openxmlformats.org/markup-compatibility/2006',
                )
                ?.rawStr(),
        ).toContain('<w:tbl><w:tc/></w:tbl>');
    });
    it('从正文表格开始计数，表格深度与行内深度相互独立', () => {
        const nested = (depth: number) =>
            `${'<w:tbl><w:tblPr/><w:tr><w:tc>'.repeat(depth)}<w:p>${'<w:hyperlink>'.repeat(32)}<w:r/>${'</w:hyperlink>'.repeat(32)}</w:p>${'</w:tc></w:tr></w:tbl>'.repeat(depth)}`;
        expect(openBody(nested(32)).parts.document.body?.blocks).toHaveLength(1);
        expect(() => openBody(nested(33))).toThrowError(
            expect.objectContaining({ code: 'INVALID_DOCUMENT', path: `/${path}` }),
        );
    });
    it.each([
        '<w:sectPr/><w:tbl/>',
        '<w:p><w:pPr><w:sectPr><w:headerReference w:type="first"/></w:sectPr></w:pPr></w:p>',
        '<w:sectPr><w:cols/><w:pgNumType/></w:sectPr>',
        '<w:tbl><w:tr/><w:tblPr/></w:tbl>',
        '<w:tbl><w:tblPr/><w:tr><w:tc><w:tbl><w:tblPr/><w:tr><w:tc><w:tcPr><w:vMerge w:val="start"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl>',
    ])('打开时报告主文档实际路径 %s', (xml) =>
        expect(() => openBody(xml)).toThrowError(
            expect.objectContaining({
                name: 'DocxError',
                code: 'INVALID_DOCUMENT',
                path: `/${path}`,
            }),
        ),
    );
});
