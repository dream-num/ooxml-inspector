import { strToU8 } from 'fflate';
import { expect, it } from 'vitest';
import { openDocument } from '../../src/index.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

const wrap = (xml: string) => `<w:sdt><w:sdtContent>${xml}</w:sdtContent></w:sdt>`;
const run = (s: string) => `<w:r><w:t>${s}</w:t></w:r>`;
const p = (s: string) => `<w:p>${run(s)}</w:p>`;
const cell = (s: string) => `<w:tc>${p(s)}</w:tc>`;

it.each([
    [word, office],
    [strictWord, strictOffice],
] as const)('四处控件保序，已有块、表格与文本视图均跳过控件 %s', (ns, type) => {
    const hidden = wrap(run('隐藏'));
    const inline = `<w:p>${run('甲')}${hidden}<w:hyperlink>${hidden}${run('乙')}</w:hyperlink><w:fldSimple w:instr=" PAGE ">${hidden}${run('丙')}</w:fldSimple></w:p>`;
    const row = `<w:tr>${cell('A')}${wrap(wrap(cell('B') + cell('C')))}<w:sdt/><w:tc>${wrap(p('D'))}${inline}</w:tc></w:tr>`;
    const table = `<w:tbl><w:tblPr/><w:tr/>${wrap(wrap(row + row))}<w:sdt/>${row}</w:tbl>`;
    const doc = openDocument(
        makePackage({
            xml: documentXml(
                `<w:body>${wrap(wrap(p('前') + table))}${inline}${table}${p('尾')}</w:body>`,
                '',
                ns,
            ),
            relationships: `<Relationship Id="main" Type="${type}" Target="word/document.xml"/>`,
        }),
    );
    expect(doc.parts.document.body?.blocks[0]).toMatchObject({
        type: 'sdt',
        sdtContent: [{ type: 'sdt', sdtContent: [{ type: 'paragraph' }, { type: 'table' }] }],
    });
    expect(doc.blocks().map((b) => b.kind)).toEqual(['paragraph', 'table', 'paragraph']);
    expect(doc.paragraphs()).toHaveLength(2);
    expect(doc.text()).toBe('甲乙丙\n尾');
    expect(doc.paragraphs()[0]?.text()).toBe('甲乙丙');
    expect(doc.paragraphs()[0]?.partModel.content).toMatchObject([
        { type: 'run' },
        { type: 'sdt' },
        { type: 'hyperlink', content: [{ type: 'sdt' }, { type: 'run' }] },
        { type: 'simpleField', content: [{ type: 'sdt' }, { type: 'run' }] },
    ]);
    expect(doc.tables()).toHaveLength(1);
    const t = doc.tables()[0];
    expect(t?.partModel.sdtRows).toMatchObject([
        {
            index: 1,
            sdtContent: { rows: [], sdtRows: [{ index: 0, sdtContent: { rows: [{}, {}] } }] },
        },
        { index: 2, sdtContent: undefined },
    ]);
    expect(t?.rows()).toHaveLength(2);
    const tr = t?.rows()[1];
    expect(tr?.partModel.sdtCells).toMatchObject([
        {
            index: 1,
            sdtContent: { cells: [], sdtCells: [{ index: 0, sdtContent: { cells: [{}, {}] } }] },
        },
        { index: 2, sdtContent: undefined },
    ]);
    expect(tr?.cells().map((c) => c.text())).toEqual(['A', '甲乙丙']);
    expect(tr?.cells()[1]?.blocks()).toHaveLength(1);
    expect(tr?.cells()[1]?.partModel.blocks[0]?.type).toBe('sdt');
});

it.each(['footnotes', 'endnotes'] as const)('按需聚合 %s 中的控件诊断且不提升内容', (kind) => {
    const item = kind.slice(0, -1);
    const doc = openDocument(
        makePackage({
            entries: {
                'word/_rels/document.xml.rels': strToU8(
                    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="n" Type="${office.replace(/officeDocument$/, kind)}" Target="n.xml"/></Relationships>`,
                ),
                'word/n.xml': strToU8(
                    `<w:${kind} xmlns:w="${word}"><w:${item} w:id="1"><w:sdt><w:sdtPr><w:lock w:val="bad"/></w:sdtPr></w:sdt></w:${item}></w:${kind}>`,
                ),
            },
        }),
    );
    expect(doc.diagnostics()).toEqual([]);
    const notes =
        kind === 'footnotes' ? doc.parts.footnotes()?.footnotes : doc.parts.endnotes()?.endnotes;
    expect(notes?.[0]?.blocks).toMatchObject([{ type: 'sdt' }]);
    doc.parts[kind]();
    expect(doc.diagnostics()).toMatchObject([
        { code: 'INVALID_VALUE', path: '/word/n.xml', rawValue: 'bad' },
    ]);
});
