import { describe, expect, it } from 'vitest';
import { FParagraph, FTable } from '../../src/facade/document/blocks.js';
import { readParagraph } from '../../src/parts/shared/paragraph.js';
import { readTable } from '../../src/parts/shared/table.js';
import { alternate } from '../drawing.js';
import { strictWord, word } from '../package.js';
import { readShared } from './shared.js';

function paragraph(children: string, ns = word) {
    return new FParagraph(readShared('p', children, readParagraph, ns), ns === strictWord);
}

describe('段落门面', () => {
    it('只读取直接样式，区分省略、空标识和显式标识', () => {
        expect(paragraph('').styleId).toBeUndefined();
        expect(paragraph('<w:pPr/>').styleId).toBeUndefined();
        expect(paragraph('<w:pPr><w:pStyle w:val=""/></w:pPr>').styleId).toBe('');
        expect(paragraph('<w:pPr><w:pStyle w:val="Title"/></w:pPr>').styleId).toBe('Title');
    });

    it('保留原文和空白，映射制表、各类换行和连字符，略过符号与绘图', () => {
        const p = paragraph(`<w:r><w:t> A </w:t><w:tab/><w:t xml:space="preserve"> B </w:t>
            <w:br/><w:br w:type="page"/><w:br w:type="column"/><w:cr/>
            <w:noBreakHyphen/><w:softHyphen/><w:sym w:font="Symbol" w:char="F061"/>
            <w:drawing/></w:r><w:r/><w:r><w:t>C&amp;D</w:t></w:r>`);
        expect(p.text()).toBe(' A \t B \n\n\n\n-C&D');
    });

    it('递归读取链接和简单域，保留复杂域结果，略过书签、域字符和指令', () => {
        const p = paragraph(`<w:bookmarkStart w:id="0" w:name="abc"/>
            <w:hyperlink r:id="missing"><w:r><w:t>第</w:t></w:r>
                <w:fldSimple w:instr=" PAGE "><w:hyperlink><w:r><w:t>7</w:t></w:r></w:hyperlink></w:fldSimple>
            </w:hyperlink><w:bookmarkEnd w:id="0"/>
            <w:r><w:t>页，共</w:t><w:fldChar w:fldCharType="begin"/>
                <w:instrText> NUMPAGES </w:instrText><w:fldChar w:fldCharType="separate"/>
                <w:t>9</w:t><w:fldChar w:fldCharType="end"/><w:t>页</w:t></w:r>`);
        expect(p.text()).toBe('第7页，共9页');
    });

    it.each([word, strictWord])(
        '按 URI 选择首个全部满足的分支，递归展开且保留其他分支 %s',
        (ns) => {
            const p = paragraph(
                `<w:r><mc:AlternateContent>
            <mc:Choice Requires="w x"><w:t>另一变体的关系</w:t></mc:Choice>
            <mc:Choice xmlns:local="${ns}" Requires="local r">
                <w:t>A</w:t>${alternate('<w:t>B</w:t>', '<w:t>C</w:t>')}
            </mc:Choice>
            <mc:Choice Requires="w"><w:t>D</w:t></mc:Choice>
            <mc:Fallback><w:t>E</w:t></mc:Fallback>
        </mc:AlternateContent></w:r>`,
                ns,
            );
            expect(p.text()).toBe('AB');
            const first = p.partModel.content[0];
            const item = first?.type === 'run' && first.run.content[0];
            if (!item || item.type !== 'alternateContent') throw new Error('缺少兼容分支');
            expect(item.alternateContent.choices).toHaveLength(3);
            expect(item.alternateContent.fallback?.content).toMatchObject([{ text: 'E' }]);
        },
    );

    it('递归展开回退，缺少回退或命中空分支均不产生文本', () => {
        const p = paragraph(`<w:r xmlns:unknown="urn:unknown"><w:t>A</w:t>
            <mc:AlternateContent><mc:Choice Requires="unknown"><w:t>X</w:t></mc:Choice>
                <mc:Fallback>${alternate('<w:t>B</w:t>')}</mc:Fallback></mc:AlternateContent>
            <mc:AlternateContent><mc:Choice Requires="unknown"><w:t>Y</w:t></mc:Choice></mc:AlternateContent>
            ${alternate('', '<w:t>Z</w:t>')}<w:t>C</w:t></w:r>`);
        expect(p.text()).toBe('ABC');
    });
});

describe('表格门面', () => {
    it('仅在缺少跨列声明时补 1，原样保留零与超出安全范围的整数', () => {
        const values = [
            '',
            '<w:tcPr/>',
            ...['0', '2', '9007199254740993'].map(
                (val) => `<w:tcPr><w:gridSpan w:val="${val}"/></w:tcPr>`,
            ),
        ];
        const row = values.map((props) => `<w:tc>${props}<w:p/></w:tc>`).join('');
        const model = readShared('tbl', `<w:tblPr/><w:tr>${row}</w:tr>`, (r, host) =>
            readTable(r, host),
        );
        const cells = new FTable(model, false).rows()[0]?.cells();
        expect(cells?.map((cell) => cell.gridSpan)).toEqual([1, 1, 0, 2, '9007199254740993']);
        expect(model.rows[0]?.cells.map((cell) => cell.tcPr?.gridSpan)).toEqual([
            undefined,
            undefined,
            0,
            2,
            '9007199254740993',
        ]);
    });
});
