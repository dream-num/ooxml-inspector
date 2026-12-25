import { XmlDocument } from '@ooxml-inspector/xml';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
    type FBodyBlock,
    FParagraph,
    FSection,
    FTable,
    FTableCell,
    FTableRow,
    openDocument,
} from '../../src/index.js';
import { inline, namespaces, picture } from '../drawing.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

afterEach(() => vi.restoreAllMocks());

function openBody(body: string, ns: string) {
    const strict = ns === strictWord;
    return openDocument(
        makePackage({
            relationships: `<Relationship Id="doc" Type="${strict ? strictOffice : office}" Target="word/document.xml"/>`,
            xml: documentXml(
                `<w:body>${body}</w:body>`,
                `${namespaces(strict)} xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex"
            xmlns:other="${strict ? word : strictWord}" w:conformance="${strict ? 'transitional' : 'strict'}"`,
                ns,
            ),
        }),
    );
}

describe('主文档门面', () => {
    it.each(['', '<w:body/>'])('缺失或空正文返回稳定的空列表与空串 %s', (body) => {
        const doc = openDocument(makePackage({ xml: documentXml(body) }));
        for (const method of ['blocks', 'paragraphs', 'tables', 'sections'] as const) {
            const items = doc[method]();
            expect(items).toEqual([]);
            expect(doc[method]()).toBe(items);
        }
        expect(doc.text()).toBe('');
    });

    it.each([word, strictWord])('按序投影直属块，保留空段、嵌套层级和模型身份 %s', (ns) => {
        const doc = openBody(
            `<w:p><w:pPr><w:pStyle w:val="Heading"/><w:numPr><w:numId w:val="7"/></w:numPr>
            <w:sectPr><w:pgNumType w:start="3"/></w:sectPr></w:pPr><w:r><w:t>甲</w:t></w:r></w:p>
            <w:tbl><w:tblPr/><w:tr><w:tc>
                <w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>外</w:t></w:r></w:p>
                <w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><mc:AlternateContent>
                    <mc:Choice Requires="other"><w:t>错</w:t></mc:Choice>
                    <mc:Choice Requires="w wp a pic c r cx cx1"><w:t>内</w:t></mc:Choice>
                </mc:AlternateContent></w:r></w:p></w:tc></w:tr></w:tbl>
                <w:p/><w:p><w:r><w:t>尾</w:t></w:r></w:p>
            </w:tc></w:tr></w:tbl>
            <w:p/><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>乙</w:t></w:r></w:p>
            <w:tbl><w:tblPr/></w:tbl><w:sectPr><w:pgNumType w:start="5"/></w:sectPr>`,
            ns,
        );
        const tree = vi.spyOn(XmlDocument, 'parseBytes');
        const bytes = vi.spyOn(doc.rawPart, 'bytes');
        const sections = doc.sections();
        const blocks: readonly FBodyBlock[] = doc.blocks();
        const paragraphs = doc.paragraphs();
        const tables = doc.tables();
        expect(doc.blocks()).toBe(blocks);
        expect(doc.paragraphs()).toBe(paragraphs);
        expect(doc.tables()).toBe(tables);
        expect(doc.sections()).toBe(sections);
        expect(blocks.map((b) => b.kind)).toEqual([
            'paragraph',
            'table',
            'paragraph',
            'paragraph',
            'table',
        ]);
        expect(paragraphs.map((p) => p.styleId)).toEqual(['Heading', undefined, undefined]);
        expect(paragraphs[0]).toBeInstanceOf(FParagraph);
        expect(tables[0]).toBeInstanceOf(FTable);
        expect(tables).toHaveLength(2);
        for (const [i, block] of blocks.entries()) {
            const model = doc.parts.document.body?.blocks[i];
            if (model?.type !== 'paragraph' && model?.type !== 'table')
                throw new Error('缺少正文段落或表格');
            expect(block.partModel).toBe(
                model.type === 'paragraph' ? model.paragraph : model.table,
            );
            expect(
                block.kind === 'paragraph' ? paragraphs.includes(block) : tables.includes(block),
            ).toBe(true);
        }
        expect(doc.text()).toBe('甲\n\n乙');
        expect(sections[0]).toBeInstanceOf(FSection);
        expect(sections.map((s) => s.partModel.pgNumType?.start)).toEqual([3, undefined, 5]);
        expect(sections[0]?.partModel).toBe(paragraphs[0]?.partModel.pPr?.sectPr);
        expect(sections[1]?.partModel).toBe(paragraphs[2]?.partModel.pPr?.sectPr);
        expect(sections[2]?.partModel).toBe(doc.parts.document.body?.sectPr);

        const table = tables[0];
        const row = table?.rows()[0];
        const cell = row?.cells()[0];
        if (!table || !row || !cell) throw new Error('缺少外表单元格');
        expect(row).toBeInstanceOf(FTableRow);
        expect(cell).toBeInstanceOf(FTableCell);
        expect(row.partModel).toBe(table.partModel.rows[0]);
        expect(cell.partModel).toBe(row.partModel.cells[0]);
        expect(table.rows()).toBe(table.rows());
        expect(row.cells()).toBe(row.cells());
        expect(cell.blocks()).toBe(cell.blocks());
        expect(cell.text()).toBe('外\n\n尾');
        const nested = cell.blocks()[1];
        if (nested?.kind !== 'table') throw new Error('缺少内表');
        expect(nested.rows()[0]?.cells()[0]?.text()).toBe('内');
        expect(tree).not.toHaveBeenCalled();
        expect(bytes).not.toHaveBeenCalled();
    });

    it.each([word, strictWord])('文本跳过绘图与未选分支，图片入口仍检查所有分支 %s', (ns) => {
        const doc = openBody(
            `<w:p><w:r><mc:AlternateContent>
            <mc:Choice Requires="w wp14"><w:drawing>${inline(picture())}</w:drawing></mc:Choice>
            <mc:Fallback><w:t>回退</w:t></mc:Fallback>
        </mc:AlternateContent></w:r></w:p>`,
            ns,
        );
        expect(doc.text()).toBe('回退');
        expect(() => doc.parts.embeddedPictures()).toThrowError(
            expect.objectContaining({ code: 'INVALID_IMAGE' }),
        );
        expect(doc.sections()).toEqual([]);
    });
});
