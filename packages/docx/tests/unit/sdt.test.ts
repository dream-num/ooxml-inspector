import { describe, expect, it } from 'vitest';
import { readBlockContainer } from '../../src/parts/shared/block.js';
import { strictWord, word } from '../package.js';
import { hostError, readShared } from './shared.js';

const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const wrap = (content: string) => `<w:sdt><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const props = (xml: string) => `<w:sdt xmlns:x="${w14}"><w:sdtPr>${xml}</w:sdtPr></w:sdt>`;
function parse(xml: string, ns = word) {
    return readShared(
        'hdr',
        xml,
        (r, host) => {
            const { blocks } = readBlockContainer(r, host, 'hdr');
            return { blocks, diagnostics: host.ctx.diagnostics() };
        },
        ns,
    );
}

describe.each([word, strictWord])('内容控件 %s', (ns) => {
    it('页眉跳过直属 altChunk，块级 sdtContent 拒绝直属 altChunk', () => {
        const chunk = '<w:altChunk r:id="chunk"/>';
        expect(parse(chunk, ns).blocks).toEqual([]);
        expect(() => parse(wrap(chunk), ns)).toThrowError(hostError);
    });
    it('保留替换格式、标识、锁定、占位、映射、导航和结束字符的多组属性', () => {
        const xml = props(`<w:rPr><w:b/></w:rPr><w:alias w:val=""/><w:tag w:val="key"/>
            <w:id w:val="-001"/><w:lock w:val="sdtLocked"/>
            <w:placeholder><w:docPart w:val="Hint"/></w:placeholder>
            <w:temporary/><w:showingPlcHdr w:val="false"/>
            <w:dataBinding w:prefixMappings="xmlns:d='urn:probe'" w:xpath="/d:r" w:storeItemID="X"/>
            <w:label w:val="+2"/><w:tabIndex w:val="18446744073709551615"/>
            <w:text w:multiLine="0"/>`).replace(
            '</w:sdt>',
            '<w:sdtEndPr><w:rPr/><w:rPr><w:i/></w:rPr></w:sdtEndPr></w:sdt>',
        );
        expect(parse(xml, ns)).toMatchObject({
            diagnostics: [],
            blocks: [
                {
                    type: 'sdt',
                    sdtPr: {
                        rPr: { b: true },
                        alias: '',
                        tag: 'key',
                        id: '-001',
                        lock: 'sdtLocked',
                        placeholder: { docPart: 'Hint' },
                        temporary: true,
                        showingPlcHdr: false,
                        dataBinding: {
                            prefixMappings: "xmlns:d='urn:probe'",
                            xpath: '/d:r',
                            storeItemID: 'X',
                        },
                        label: '+2',
                        tabIndex: '18446744073709551615',
                        control: { type: 'text', multiLine: false },
                    },
                    sdtEndPr: { rPr: [{}, { i: true }] },
                    sdtContent: undefined,
                },
            ],
        });
    });
    it('区分空控件、空内容、空属性与缺值的锁和映射', () => {
        const { blocks, diagnostics } = parse(
            `<w:sdt/>${wrap('')}<w:sdt><w:sdtPr/><w:sdtEndPr/></w:sdt>${props('<w:lock/><w:dataBinding w:xpath=""/>')}`,
            ns,
        );
        expect(blocks).toMatchObject([
            { type: 'sdt', sdtContent: undefined },
            { sdtContent: [] },
            { sdtPr: {}, sdtEndPr: { rPr: [] } },
            { sdtPr: { lock: undefined, dataBinding: { xpath: '', storeItemID: undefined } } },
        ]);
        expect(diagnostics).toEqual([]);
    });
    it.each(['sdtLocked', 'contentLocked', 'sdtContentLocked', 'unlocked'])(
        '保留显式锁定 %s',
        (lock) => {
            expect(parse(props(`<w:lock w:val="${lock}"/>`), ns).blocks).toMatchObject([
                { sdtPr: { lock } },
            ]);
        },
    );
    it.each(['picture', 'richText', 'group', 'bibliography', 'citation', 'equation'])(
        '保留空类型 %s',
        (type) => {
            expect(parse(props(`<w:${type}/>`), ns).blocks).toMatchObject([
                { sdtPr: { control: { type } } },
            ]);
        },
    );
    it.each(['comboBox', 'dropDownList'])('保留 %s 的空列表项与原顺序', (type) => {
        expect(
            parse(
                props(
                    `<w:${type} w:lastValue="b"><w:listItem/><w:listItem w:displayText="乙" w:value="b"/></w:${type}>`,
                ),
                ns,
            ).blocks,
        ).toMatchObject([
            {
                sdtPr: {
                    control: {
                        type,
                        lastValue: 'b',
                        listItems: [
                            { displayText: undefined, value: undefined },
                            { displayText: '乙', value: 'b' },
                        ],
                    },
                },
            },
        ]);
    });
    it.each(['docPartObj', 'docPartList'])('保留 %s 的部件库、分类与唯一性', (type) => {
        expect(
            parse(
                props(
                    `<w:${type}><w:docPartGallery w:val="G"/><w:docPartCategory w:val="C"/><w:docPartUnique/></w:${type}>`,
                ),
                ns,
            ).blocks,
        ).toMatchObject([
            {
                sdtPr: {
                    control: {
                        type,
                        docPartGallery: 'G',
                        docPartCategory: 'C',
                        docPartUnique: true,
                    },
                },
            },
        ]);
    });
    it('保留日期词法和扩展复选框声明', () => {
        const date = props(
            `<w:date w:fullDate="2024-03-04T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="date"/><w:calendar w:val="gregorian"/></w:date>`,
        );
        const box = props(
            '<x:checkbox><x:checked x:val="1"/><x:checkedState x:font="MS Gothic" x:val="2612"/><x:uncheckedState x:val="2610"/></x:checkbox>',
        );
        expect(parse(date + box, ns).blocks).toMatchObject([
            {
                sdtPr: {
                    control: {
                        type: 'date',
                        fullDate: '2024-03-04T00:00:00Z',
                        dateFormat: 'yyyy-MM-dd',
                        lid: 'en-US',
                        storeMappedDataAs: { val: 'date' },
                        calendar: { val: 'gregorian' },
                    },
                },
            },
            {
                sdtPr: {
                    control: {
                        type: 'checkbox',
                        checked: true,
                        checkedState: { font: 'MS Gothic', val: '2612' },
                        uncheckedState: { val: '2610' },
                    },
                },
            },
        ]);
    });
    it.each([
        '<w:sdt><w:p/></w:sdt>',
        '<w:sdt><w:sdtContent/><w:sdtContent/></w:sdt>',
        '<w:sdt><w:sdtContent/><w:sdtPr/></w:sdt>',
        wrap('<w:r/>'),
        `<w:p>${wrap('<w:p/>')}</w:p>`,
        `<w:tbl><w:tblPr/>${wrap('<w:tc/>')}</w:tbl>`,
        `<w:tbl><w:tblPr/><w:tr>${wrap('<w:tr/>')}</w:tr></w:tbl>`,
        ...[
            '<w:id/>',
            '<w:id w:val="1"/><w:tag w:val="a"/>',
            '<w:placeholder/>',
            '<w:text/><w:richText/>',
            '<w:text/><x:checkbox/>',
            '<w:dataBinding xpath="x"/>',
            '<w:date w:fullDate="2025-02-29T00:00:00Z"/>',
            '<w:date><w:calendar w:val="bad"/></w:date>',
            '<x:checkbox><x:checked x:val="on"/></x:checkbox>',
            '<x:checkbox><x:checkedState x:val="F"/></x:checkbox>',
        ].map(props),
    ])('拒绝结构或词法错误并保留宿主错误 %s', (xml) =>
        expect(() => parse(xml, ns)).toThrowError(hostError),
    );
});

it('仅 Transitional 放行非法锁值并记录原文，开关使用宿主词法', () => {
    const xml = props('<w:lock w:val="badLock"/>');
    expect(parse(xml)).toMatchObject({
        blocks: [{ sdtPr: { lock: undefined } }],
        diagnostics: [
            {
                code: 'INVALID_VALUE',
                element: 'lock',
                attribute: 'val',
                rawValue: 'badLock',
                path: '/word/header2.xml',
            },
        ],
    });
    expect(() => parse(xml, strictWord)).toThrowError(hostError);
    const toggle = props('<w:temporary w:val="on"/>');
    expect(parse(toggle).blocks).toMatchObject([{ sdtPr: { temporary: true } }]);
    expect(() => parse(toggle, strictWord)).toThrowError(hostError);
});

it('沿块、行、格、行内路径合计 32 层，兄弟节点独立计数', () => {
    const nested = (n: number, inner: string) =>
        '<w:sdt><w:sdtContent>'.repeat(n) + inner + '</w:sdtContent></w:sdt>'.repeat(n);
    const body = (n: number) =>
        nested(
            8,
            `<w:tbl><w:tblPr/>${nested(8, `<w:tr>${nested(8, `<w:tc><w:p>${nested(n, '<w:r/>')}</w:p></w:tc>`)}</w:tr>`)}</w:tbl>`,
        );
    expect(parse(body(8) + nested(32, '')).blocks).toHaveLength(2);
    expect(() => parse(body(9))).toThrowError(hostError);
});

it('修订与超链接跨行内控件保留删除语境和各自的嵌套上限', () => {
    const deletion = (text: string) =>
        `<w:p><w:del w:id="1">${wrap(`<w:hyperlink><w:r><w:${text}>D</w:${text}></w:r></w:hyperlink>`)}</w:del></w:p>`;
    expect(parse(deletion('delText')).blocks).toMatchObject([
        {
            paragraph: {
                content: [
                    {
                        content: [
                            {
                                type: 'sdt',
                                sdtContent: [
                                    { content: [{ run: { content: [{ type: 'delText' }] } }] },
                                ],
                            },
                        ],
                    },
                ],
            },
        },
    ]);
    expect(() => parse(deletion('t'))).toThrowError(hostError);
    for (const [start, end] of [
        ['<w:ins w:id="1">', '</w:ins>'],
        ['<w:hyperlink>', '</w:hyperlink>'],
    ] as const) {
        const xml = (n: number) =>
            `<w:p>${start.repeat(n)}${wrap(start + end)}${end.repeat(n)}</w:p>`;
        expect(parse(xml(31)).blocks).toHaveLength(1);
        expect(() => parse(xml(32))).toThrowError(hostError);
    }
});
