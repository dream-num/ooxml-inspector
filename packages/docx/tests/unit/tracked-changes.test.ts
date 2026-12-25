import { describe, expect, it } from 'vitest';
import { readBlockContainer } from '../../src/parts/shared/block.js';
import { strictWord, word } from '../package.js';
import { hostError, readShared } from './shared.js';

function body(xml: string, ns = word) {
    return readShared('body', xml, (r, host) => readBlockContainer(r, host, 'body'), ns);
}

function paragraph(xml: string, ns = word) {
    const block = body(`<w:p>${xml}</w:p>`, ns).blocks[0];
    if (block?.type !== 'paragraph') throw new Error('缺少段落');
    return block.paragraph;
}

const date = '2024-03-04T05:06:00';
const changes = ['ins', 'del', 'moveFrom', 'moveTo'];
const mark = (name: string) => `<w:${name} w:id="1"/>`;

describe.each([word, strictWord])('修订内容与移动范围 %s', (ns) => {
    it('保留空修订、重号、作者省略与空串、时区和编号字面量', () => {
        expect(
            paragraph(
                `<w:ins w:id=" -01 " w:author=""/><w:del w:id="-01"/>
            <w:moveFrom w:id="+1234567890123456789" w:date="${date}"/>
            <w:moveTo w:id="0" w:author="甲" w:date="${date}+08:00"/>`,
                ns,
            ).content,
        ).toStrictEqual([
            { type: 'ins', id: '-01', author: '', content: [] },
            { type: 'del', id: '-01', content: [] },
            { type: 'moveFrom', id: '+1234567890123456789', date, content: [] },
            { type: 'moveTo', id: '0', author: '甲', date: `${date}+08:00`, content: [] },
        ]);
    });

    it('四种修订可任意两两嵌套，不提升、改号或合并', () => {
        for (const outer of changes) {
            const inner = changes.map(mark).join('');
            expect(body(`<w:${outer} w:id="0">${inner}</w:${outer}>`, ns).blocks).toEqual([
                {
                    type: outer,
                    id: '0',
                    content: changes.map((type) => ({ type, id: '1', content: [] })),
                },
            ]);
        }
    });

    it('同一路径允许 32 层修订，第 33 层拒绝，与超链接分开计数', () => {
        const nested = (n: number) =>
            `${'<w:ins w:id="1">'.repeat(n)}<w:r/>${'</w:ins>'.repeat(n)}`;
        expect(paragraph(`<w:hyperlink>${nested(32)}</w:hyperlink>`, ns).content).toHaveLength(1);
        expect(body(nested(32) + nested(32), ns).blocks).toHaveLength(2);
        expect(() => body(nested(33), ns)).toThrowError(hostError);
        expect(() => paragraph(nested(33), ns)).toThrowError(hostError);
    });

    it('修订中按序读取书签、批注、删除文本和删除域指令，保留空白', () => {
        expect(
            paragraph(
                `<w:del w:id="2">
            <w:bookmarkStart w:id="3" w:name="a"/><w:commentRangeStart w:id="04"/>
            <w:r><w:delText xml:space="default"> D </w:delText><w:delInstrText xml:space="preserve"> PAGE </w:delInstrText><w:delText/></w:r>
            <w:commentRangeEnd w:id="04"/><w:bookmarkEnd w:id="3"/>
            </w:del>`,
                ns,
            ).content,
        ).toMatchObject([
            {
                type: 'del',
                content: [
                    { type: 'bookmarkStart', id: 3, name: 'a' },
                    { type: 'commentRangeStart', id: '04' },
                    {
                        type: 'run',
                        run: {
                            content: [
                                { type: 'delText', text: ' D ', preserveSpace: false },
                                { type: 'delInstrText', text: ' PAGE ', preserveSpace: true },
                                { type: 'delText', text: '', preserveSpace: undefined },
                            ],
                        },
                    },
                    { type: 'commentRangeEnd', id: '04' },
                    { type: 'bookmarkEnd', id: 3 },
                ],
            },
        ]);
    });

    it('删除区沿嵌套修订与兼容分支传递，不影响同级的后续片段', () => {
        const nested = (name: string) => `<w:del w:id="1"><w:ins w:id="2"><w:r>
            <mc:AlternateContent><mc:Choice Requires="w"><w:${name}>D</w:${name}></mc:Choice></mc:AlternateContent>
            </w:r></w:ins></w:del><w:r><w:t>A</w:t></w:r>`;
        expect(paragraph(nested('delText'), ns).content.map((item) => item.type)).toEqual([
            'del',
            'run',
        ]);
        expect(() => paragraph(nested('t'), ns)).toThrowError(hostError);
    });

    it('三种位置均可读取移动范围，起点可单独给出列号，不强制配对', () => {
        const xml = `<w:moveFromRangeStart w:id="+01" w:name="pair" w:author="" w:date="${date}Z" w:colFirst="0" w:colLast="9007199254740993" w:displacedByCustomXml="next"/>
            <w:moveFromRangeEnd w:id="+01" w:displacedByCustomXml="prev"/>
            <w:moveToRangeStart w:id="2" w:name="" w:colFirst="3"/><w:moveToRangeEnd w:id="5"/>`;
        const expected = [
            {
                type: 'moveFromRangeStart',
                id: '+01',
                name: 'pair',
                author: '',
                date: `${date}Z`,
                colFirst: 0,
                colLast: '9007199254740993',
                displacedByCustomXml: 'next',
            },
            { type: 'moveFromRangeEnd', id: '+01', displacedByCustomXml: 'prev' },
            { type: 'moveToRangeStart', id: '2', name: '', colFirst: 3 },
            { type: 'moveToRangeEnd', id: '5' },
        ];
        expect(body(xml, ns).blocks).toStrictEqual(expected);
        expect(paragraph(xml, ns).content).toStrictEqual(expected);
        expect(paragraph(`<w:ins w:id="7">${xml}</w:ins>`, ns).content).toStrictEqual([
            { type: 'ins', id: '7', content: expected },
        ]);
    });

    it.each(['p', 'tbl', 'hyperlink', 'fldSimple', 'subDoc', 't', 'rPr'])(
        '拒绝修订直属的 %s',
        (name) => {
            expect(() => body(`<w:ins w:id="1"><w:${name}/></w:ins>`, ns)).toThrowError(hostError);
        },
    );
    it.each([
        '<w:del/>',
        '<w:moveFrom/>',
        '<w:moveTo id="1"/>',
        '<w:ins w:id=""/>',
        '<w:del w:id="1.0"/>',
        '<w:ins w:id="1" w:date="2024-03-04"/>',
        '<w:moveFromRangeStart w:id="1"/>',
        '<w:moveToRangeStart w:name="a"/>',
        '<w:moveToRangeEnd/>',
        '<w:moveFromRangeStart w:name="" w:id="1" w:colLast="a"/>',
        '<w:moveToRangeStart w:name="" w:id="1" w:date="bad"/>',
        '<w:moveFromRangeEnd w:id="2" w:author="a"/>',
        '<w:moveToRangeEnd w:id="2" w:displacedByCustomXml="previous"/>',
        '<w:moveToRangeEnd w:id="1"><w:r/></w:moveToRangeEnd>',
        '<w:del w:id="1"><w:r><w:delText xml:space="bad"/></w:r></w:del>',
        '<w:del w:id="1"><w:r><w:delInstrText><w:tab/></w:delInstrText></w:r></w:del>',
        '<w:del w:id="1"><w:r><w:t>D</w:t></w:r></w:del>',
        '<w:r><w:delText>A</w:delText></w:r>',
        '<w:ins w:id="1"/><w:pPr/>',
    ])('拒绝缺失、错位或非法声明 %s', (xml) =>
        expect(() => paragraph(xml, ns)).toThrowError(hostError),
    );
});

const markProps = (xml: string) => `<w:p><w:pPr><w:rPr>${xml}</w:rPr></w:pPr></w:p>`;
const runProps = (xml: string) => `<w:p><w:r><w:rPr>${xml}</w:rPr></w:r></w:p>`;
const table = (xml: string) => `<w:tbl><w:tblPr/>${xml}</w:tbl>`;
const row = (xml: string) => table(`<w:tr><w:trPr>${xml}</w:trPr></w:tr>`);
const cell = (xml: string) => table(`<w:tr><w:tc><w:tcPr>${xml}</w:tcPr><w:p/></w:tc></w:tr>`);

describe('段落标记、行与单元格修订', () => {
    it('段落标记的四种修订在基础字符属性前，行插入与删除在基础属性后', () => {
        const xml =
            markProps(`${changes.map(mark).join('')}<w:b/>`) +
            row(`<w:cantSplit/>${mark('ins')}${mark('del')}`);
        expect(body(xml).blocks).toMatchObject([
            {
                paragraph: {
                    pPr: {
                        rPr: {
                            ins: { id: '1' },
                            del: { id: '1' },
                            moveFrom: { id: '1' },
                            moveTo: { id: '1' },
                            b: true,
                        },
                    },
                },
            },
            {
                table: {
                    rows: [{ trPr: { cantSplit: true, ins: { id: '1' }, del: { id: '1' } } }],
                },
            },
        ]);
    });
    it.each(['cellIns', 'cellDel', 'cellMerge'])('单元格可单独声明 %s，不补合并状态', (type) => {
        const block = body(cell(mark(type))).blocks[0];
        if (block?.type !== 'table') throw new Error('缺少表格');
        expect(block.table.rows[0]?.cells[0]?.tcPr?.cellChange).toStrictEqual({ type, id: '1' });
    });
    it.each([
        markProps(mark('ins').repeat(2)),
        markProps(mark('moveTo') + mark('del')),
        markProps(`<w:i/>${mark('ins')}`),
        markProps('<w:ins/>'),
        markProps('<w:del w:id="1"><w:r/></w:del>'),
        runProps(mark('ins')),
        row('<w:ins/>'),
        row(mark('del') + mark('ins')),
        row(`${mark('ins')}<w:cantSplit/>`),
        row(mark('del').repeat(2)),
        cell(mark('cellIns') + mark('cellDel')),
        cell(mark('cellDel') + mark('cellMerge')),
        cell(`${mark('cellIns')}<w:vMerge/>`),
        cell('<w:cellMerge w:id="1" w:vMerge="continue"/>'),
        cell('<w:cellMerge w:id="1" w:vMergeOrig="restart"/>'),
        cell('<w:cellDel/>'),
    ])('拒绝乱序、重复、互斥或非法的结构修订 %s', (xml) =>
        expect(() => body(xml)).toThrowError(hostError),
    );
});

const wrappers: [string, string, (content: string) => string, string][] = [
    ['段落', 'pPr', (x) => `<w:p><w:pPr>${x}</w:pPr></w:p>`, '<w:keepNext/>'],
    ['段落标记', 'rPr', markProps, '<w:b/>'],
    ['文本片段', 'rPr', runProps, '<w:b/>'],
    [
        '表格',
        'tblPr',
        (x) => `<w:tbl><w:tblPr>${x}</w:tblPr></w:tbl>`,
        '<w:tblDescription w:val="x"/>',
    ],
    ['表格行', 'trPr', row, '<w:tblHeader/>'],
    ['单元格', 'tcPr', cell, '<w:vMerge/>'],
    ['节', 'sectPr', (x) => `<w:sectPr>${x}</w:sectPr>`, '<w:titlePg/>'],
    ['网格', 'tblGrid', (x) => table(`<w:tblGrid>${x}</w:tblGrid>`), '<w:gridCol/>'],
];

describe.each(wrappers)('%s的 %sChange', (_, name, wrap, base) => {
    const snapshot = `<w:${name}/>`;
    const change = (xml: string) => `<w:${name}Change w:id="1">${xml}</w:${name}Change>`;
    const valid = change(snapshot);
    it.each([word, strictWord])('检查属性顺序、基数和原属性边界 %s', (ns) => {
        expect(() => body(wrap(base + valid), ns)).not.toThrow();
        const invalid = [
            `<w:${name}Change>${snapshot}</w:${name}Change>`,
            change(snapshot.repeat(2)),
            change('<w:r/>'),
            valid.repeat(2),
            valid + base,
            change(`<w:${name}>${valid}</w:${name}>`),
        ];
        if (name !== 'sectPr') invalid.push(change(''));
        for (const xml of invalid) expect(() => body(wrap(xml), ns), xml).toThrowError(hostError);
    });
});

describe('原属性的专属约束', () => {
    it('节属性快照可省略，显式空快照不含引用列表', () => {
        const change = (xml: string) =>
            body(`<w:sectPr><w:sectPrChange w:id="1">${xml}</w:sectPrChange></w:sectPr>`).sectPr
                ?.sectPrChange;
        expect(change('')).toStrictEqual({ id: '1', sectPr: undefined });
        expect(change('<w:sectPr/>')?.sectPr).toBeDefined();
        expect(change('<w:sectPr/>')?.sectPr).not.toHaveProperty('headerReferences');
    });
    it.each([
        ...['rPr', 'sectPr'].map(
            (x) =>
                `<w:p><w:pPr><w:pPrChange w:id="1"><w:pPr><w:${x}/></w:pPr></w:pPrChange></w:pPr></w:p>`,
        ),
        runProps(`<w:rPrChange w:id="1"><w:rPr>${mark('del')}</w:rPr></w:rPrChange>`),
        ...['ins', 'del'].map((x) =>
            row(`<w:trPrChange w:id="1"><w:trPr>${mark(x)}</w:trPr></w:trPrChange>`),
        ),
        ...['headerReference', 'footerReference'].map(
            (x) =>
                `<w:sectPr><w:sectPrChange w:id="1"><w:sectPr><w:${x} w:type="default" r:id="h"/></w:sectPr></w:sectPrChange></w:sectPr>`,
        ),
        ...['author="a"', `date="${date}"`].map((x) =>
            table(
                `<w:tblGrid><w:tblGridChange w:id="1" w:${x}><w:tblGrid/></w:tblGridChange></w:tblGrid>`,
            ),
        ),
    ])('拒绝原属性中禁用的标记和网格修订的额外属性 %s', (xml) =>
        expect(() => body(xml)).toThrowError(hostError),
    );
    it('快照沿用宿主变体词法', () => {
        const xml = cell('<w:tcPrChange w:id="1"><w:tcPr><w:hMerge/></w:tcPr></w:tcPrChange>');
        expect(() => body(xml)).not.toThrow();
        expect(() => body(xml, strictWord)).toThrowError(hostError);
    });
});
