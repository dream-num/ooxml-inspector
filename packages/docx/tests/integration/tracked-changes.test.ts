import { strToU8 } from 'fflate';
import { describe, expect, it } from 'vitest';
import { openDocument } from '../../src/index.js';
import { relNs } from '../drawing.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

function open(body: string, ns = word) {
    const strict = ns === strictWord;
    return openDocument(
        makePackage({
            xml: documentXml(
                `<w:body>${body}</w:body>`,
                strict ? 'w:conformance="strict"' : '',
                ns,
            ),
            relationships: `<Relationship Id="main" Type="${strict ? strictOffice : office}" Target="word/document.xml"/>`,
        }),
    );
}

const blocks = `<w:moveFromRangeStart w:id="0" w:name="a"/>
    <w:moveFrom w:id="1"><w:r><w:t>移出</w:t></w:r></w:moveFrom>
    <w:moveFromRangeEnd w:id="0"/>
    <w:ins w:id="2"><w:r><w:t>插入</w:t></w:r></w:ins>
    <w:del w:id="3"><w:r><w:delText>删除</w:delText></w:r></w:del>
    <w:moveToRangeStart w:id="4" w:name="a"/>
    <w:moveTo w:id="5"><w:r><w:t>移入</w:t></w:r></w:moveTo>
    <w:moveToRangeEnd w:id="4"/>`;
const types = [
    'moveFromRangeStart',
    'moveFrom',
    'moveFromRangeEnd',
    'ins',
    'del',
    'moveToRangeStart',
    'moveTo',
    'moveToRangeEnd',
];
const p = `<w:p><w:r><w:t>A</w:t><w:delInstrText> PAGE </w:delInstrText></w:r>${blocks}
    <w:hyperlink>${blocks}<w:r><w:t>B</w:t></w:r></w:hyperlink>
    <w:fldSimple w:instr="PAGE">${blocks}<w:r><w:t>C</w:t></w:r></w:fldSimple></w:p>`;

describe.each([word, strictWord])('修订的 Part Model 与门面 %s', (ns) => {
    it('保留块和行内层级，门面跳过修订、移动范围及删除指令，不增加分隔符', () => {
        const doc = open(
            `${blocks}${p}<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>${blocks}${p}<w:p/></w:tc></w:tr></w:tbl><w:p/>`,
            ns,
        );
        expect(doc.parts.document.body?.blocks.map((b) => b.type)).toEqual([
            ...types,
            'paragraph',
            'table',
            'paragraph',
        ]);
        expect(doc.blocks().map((b) => b.kind)).toEqual(['paragraph', 'table', 'paragraph']);
        expect(doc.paragraphs()).toHaveLength(2);
        expect(doc.tables()).toHaveLength(1);
        const paragraph = doc.paragraphs()[0];
        expect(paragraph?.partModel.content.map((c) => c.type)).toEqual([
            'run',
            ...types,
            'hyperlink',
            'simpleField',
        ]);
        for (const item of paragraph?.partModel.content ?? []) {
            if (item.type === 'hyperlink' || item.type === 'simpleField')
                expect(item.content.map((c) => c.type)).toEqual([...types, 'run']);
        }
        expect(paragraph?.text()).toBe('ABC');
        expect(doc.text()).toBe('ABC\n');
        const cell = doc.tables()[0]?.rows()[0]?.cells()[0];
        expect(cell?.partModel.blocks.map((b) => b.type)).toEqual([
            ...types,
            'paragraph',
            'paragraph',
        ]);
        expect(cell?.blocks().map((b) => b.kind)).toEqual(['paragraph', 'paragraph']);
        expect(cell?.text()).toBe('ABC\n');
        expect(doc.diagnostics()).toEqual([]);
    });

    it('当前声明和八处变更快照分开保留，旧段落标记与旧单元格可含修订', () => {
        const doc = open(
            `<w:p><w:pPr><w:jc w:val="center"/>
            <w:rPr><w:del w:id="20"/><w:b/><w:rPrChange w:id="21"><w:rPr><w:del w:id="2"/><w:i/></w:rPr></w:rPrChange></w:rPr>
            <w:pPrChange w:id="22" w:author="" w:date="2024-03-04T05:06:00Z"><w:pPr><w:jc w:val="end"/></w:pPr></w:pPrChange>
            </w:pPr><w:r><w:rPr><w:b/><w:rPrChange w:id="23"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>P</w:t></w:r></w:p>
            <w:tbl><w:tblPr><w:jc w:val="center"/><w:tblPrChange w:id="24"><w:tblPr><w:jc w:val="end"/></w:tblPr></w:tblPrChange></w:tblPr>
            <w:tblGrid><w:gridCol w:w="2400"/><w:tblGridChange w:id="+025"><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange></w:tblGrid>
            <w:tr><w:trPr><w:cantSplit/><w:ins w:id="26"/><w:del w:id="27"/>
            <w:trPrChange w:id="28"><w:trPr><w:tblHeader/></w:trPr></w:trPrChange></w:trPr>
            <w:tc><w:tcPr><w:vMerge/><w:cellMerge w:id="32" w:vMerge="cont" w:vMergeOrig="rest"/>
            <w:tcPrChange w:id="31"><w:tcPr><w:gridSpan w:val="3"/><w:cellIns w:id="12"/></w:tcPr></w:tcPrChange></w:tcPr><w:p/></w:tc></w:tr></w:tbl>
            <w:sectPr><w:cols w:num="2"/><w:sectPrChange w:id="33"><w:sectPr><w:cols w:num="3"/></w:sectPr></w:sectPrChange></w:sectPr>`,
            ns,
        );
        const paragraph = doc.paragraphs()[0]?.partModel;
        expect(paragraph?.pPr).toMatchObject({
            jc: 'center',
            rPr: {
                del: { id: '20' },
                b: true,
                rPrChange: { id: '21', rPr: { del: { id: '2' }, i: true } },
            },
            pPrChange: { id: '22', author: '', date: '2024-03-04T05:06:00Z', pPr: { jc: 'end' } },
        });
        expect(paragraph?.pPr?.pPrChange?.pPr).not.toHaveProperty('sectPr');
        expect(paragraph?.content).toMatchObject([
            { run: { rPr: { b: true, rPrChange: { id: '23', rPr: { i: true } } } } },
        ]);
        const table = doc.tables()[0]?.partModel;
        expect(table?.tblPr).toMatchObject({
            jc: 'center',
            tblPrChange: { id: '24', tblPr: { jc: 'end' } },
        });
        expect(table?.tblGrid).toStrictEqual({
            columns: [{ w: 2400 }],
            tblGridChange: { id: '+025', tblGrid: { columns: [{ w: 1800 }, { w: 3000 }] } },
        });
        expect(table?.rows[0]).toMatchObject({
            trPr: {
                cantSplit: true,
                ins: { id: '26' },
                del: { id: '27' },
                trPrChange: { id: '28', trPr: { tblHeader: true } },
            },
            cells: [
                {
                    tcPr: {
                        cellChange: {
                            type: 'cellMerge',
                            id: '32',
                            vMerge: 'cont',
                            vMergeOrig: 'rest',
                        },
                        tcPrChange: {
                            id: '31',
                            tcPr: { gridSpan: 3, cellChange: { type: 'cellIns', id: '12' } },
                        },
                    },
                },
            ],
        });
        expect(doc.parts.document.body?.sectPr).toMatchObject({
            cols: { num: 2 },
            sectPrChange: { id: '33', sectPr: { cols: { num: 3 } } },
        });
        expect(doc.sections()).toHaveLength(1);
        expect(doc.tables()[0]?.rows()[0]?.cells()[0]?.gridSpan).toBe(1);
        expect(doc.text()).toBe('P');
        expect(doc.diagnostics()).toEqual([]);
    });
});

it('仅 Transitional 插入容器缺编号时保留 undefined 并逐条诊断，缺作者不诊断', () => {
    const xml = '<w:p><w:ins w:author="a"/><w:ins w:id="1"/></w:p><w:ins/>';
    const doc = open(xml);
    expect(doc.paragraphs()[0]?.partModel.content).toStrictEqual([
        { type: 'ins', id: undefined, author: 'a', content: [] },
        { type: 'ins', id: '1', content: [] },
    ]);
    const diagnostic = {
        code: 'MISSING_REQUIRED_ATTRIBUTE',
        element: 'ins',
        attribute: 'id',
        path: '/word/document.xml',
        message: expect.any(String),
    };
    expect(doc.parts.document.diagnostics).toStrictEqual([diagnostic, diagnostic]);
    expect(doc.diagnostics()).toStrictEqual([diagnostic, diagnostic]);
    expect(() => open(xml, strictWord)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DOCUMENT', path: '/word/document.xml' }),
    );
});

it('页眉、页脚、批注、脚注与尾注逐项保留修订，按需聚合各自的诊断', () => {
    const entries: Record<string, Uint8Array> = {};
    const links = [];
    for (const [kind, root, item] of [
        ['header', 'hdr', ''],
        ['footer', 'ftr', ''],
        ['comments', 'comments', 'comment'],
        ['footnotes', 'footnotes', 'footnote'],
        ['endnotes', 'endnotes', 'endnote'],
    ] as const) {
        const content = `${blocks}<w:ins/>`;
        const inner = item ? `<w:${item} w:id="1">${content}</w:${item}>` : content;
        entries[`word/${kind}.xml`] = strToU8(`<w:${root} xmlns:w="${word}">${inner}</w:${root}>`);
        links.push(`<Relationship Id="${kind}" Type="${relNs}/${kind}" Target="${kind}.xml"/>`);
    }
    entries['word/_rels/document.xml.rels'] = strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links.join('')}</Relationships>`,
    );
    const doc = openDocument(makePackage({ entries }));
    expect(doc.diagnostics()).toEqual([]);
    const { parts } = doc;
    for (const container of [
        parts.header('header'),
        parts.footer('footer'),
        parts.comments()?.comments[0],
        parts.footnotes()?.footnotes[0],
        parts.endnotes()?.endnotes[0],
    ]) {
        expect(container?.blocks.map((b) => b.type)).toEqual([...types, 'ins']);
    }
    expect(doc.diagnostics().map((d) => d.path)).toEqual([
        '/word/header.xml',
        '/word/footer.xml',
        '/word/comments.xml',
        '/word/footnotes.xml',
        '/word/endnotes.xml',
    ]);
});
