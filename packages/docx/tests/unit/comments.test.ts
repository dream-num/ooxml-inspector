import { openPackage } from '@ooxml-inspector/opc';
import { describe, expect, it } from 'vitest';
import { W14_NS, W15_NS, W16CEX_NS, W16CID_NS, W16_NS } from '../../src/common/namespace.js';
import {
    parseCommentsExtendedPart,
    parseCommentsExtensiblePart,
    parseCommentsIdsPart,
    parseCommentsPart,
    parsePeoplePart,
} from '../../src/parts/comments/index.js';
import { makePackage, strictWord, word } from '../package.js';

function source(root: string, ns: string, body: string) {
    const path = 'word/data.xml';
    const xml = `<x:${root} xmlns:x="${ns}" xmlns:p="${W14_NS}" xmlns:e="${W16_NS}">${body}</x:${root}>`;
    const part = openPackage(makePackage({ path, xml })).part(path);
    if (!part) throw new Error('缺少测试 Part');
    return part;
}

const comments = (body: string, ns = word) => parseCommentsPart(source('comments', ns, body));
const extended = (body: string) => parseCommentsExtendedPart(source('commentsEx', W15_NS, body));
const ids = (body: string) => parseCommentsIdsPart(source('commentsIds', W16CID_NS, body));
const extensible = (body: string) =>
    parseCommentsExtensiblePart(source('commentsExtensible', W16CEX_NS, body));
const people = (body: string) => parsePeoplePart(source('people', W15_NS, body));

describe('批注与现代线程批注的单 Part 声明', () => {
    it('五种空根保留空列表', () => {
        expect(comments('').comments).toEqual([]);
        expect(extended('').entries).toEqual([]);
        expect(ids('').entries).toEqual([]);
        expect(extensible('').entries).toEqual([]);
        expect(people('').people).toEqual([]);
    });

    it.each([word, strictWord])('按序保留重复编号、空批注和缺省或空串作者 %s', (ns) => {
        const part = comments(
            `<x:comment x:id="+001" author="忽略"/>
            <x:comment x:id="+001" x:author="" x:initials=""/>
            <x:comment x:id="-99999999999999999999" x:author="甲" x:date="2024-02-29T12:34:56"/>
            <e:wrapper><x:comment/></e:wrapper>`,
            ns,
        );
        expect(part.comments).toStrictEqual([
            { id: '+001', blocks: [] },
            { id: '+001', author: '', initials: '', blocks: [] },
            { id: '-99999999999999999999', author: '甲', date: '2024-02-29T12:34:56', blocks: [] },
        ]);
        expect(part.diagnostics).toEqual([]);
    });

    it('批注保留块级标记、信息块、表格和末段，不提升包装内段落', () => {
        const part = comments(`<x:comment x:id="0">
            <x:commentRangeStart x:id="1" x:displacedByCustomXml="next"/>
            <x:p p:paraId="00aA0001" p:textId="77777777"><x:r><x:annotationRef/><x:t>C</x:t></x:r></x:p>
            <x:tbl><x:tblPr/><x:tblGrid/><x:tr><x:tc><x:p><x:r><x:t>T</x:t></x:r></x:p></x:tc></x:tr></x:tbl>
            <x:commentRangeEnd x:id="1"/><x:sdt><x:sdtContent><x:p/></x:sdtContent></x:sdt>
            <x:p p:paraId="4C72FEBC" textId="bad" x:textId="bad"/>
        </x:comment>`);
        const blocks = part.comments[0]?.blocks;
        expect(blocks).toMatchObject([
            { type: 'commentRangeStart', id: '1', displacedByCustomXml: 'next' },
            {
                type: 'paragraph',
                paragraph: {
                    paraId: '00aA0001',
                    textId: '77777777',
                    content: [{ run: { content: [{ type: 'annotationRef' }, { text: 'C' }] } }],
                },
            },
            { type: 'table', table: { rows: [{ cells: [{ blocks: [{ type: 'paragraph' }] }] }] } },
            { type: 'commentRangeEnd', id: '1' },
            { type: 'sdt', sdtContent: [{ type: 'paragraph' }] },
            { type: 'paragraph', paragraph: { paraId: '4C72FEBC' } },
        ]);
        const last = blocks?.at(-1);
        if (last?.type !== 'paragraph') throw new Error('缺少末段');
        expect(last.paragraph.textId).toBeUndefined();
    });

    it('单独声明 w14:textId 时保留原值，不补段落标识或记录诊断', () => {
        const part = comments(
            '<x:comment x:id="1" x:author="甲"><x:p p:textId="00aA0001"/></x:comment>',
        );
        const block = part.comments[0]?.blocks[0];
        if (block?.type !== 'paragraph') throw new Error('缺少批注段落');
        expect(block.paragraph.textId).toBe('00aA0001');
        expect(block.paragraph.paraId).toBeUndefined();
        expect(part.diagnostics).toEqual([]);
    });

    it('回复指向末段，完成状态区分省略、假和真，保留未解析的标识', () => {
        expect(
            extended(`<x:commentEx x:paraId="11111111" x:done="1"/>
            <x:commentEx x:paraId="22222222" x:paraIdParent="33333333"/>
            <x:commentEx x:paraId="0000abCD" x:done="off"/>`).entries,
        ).toStrictEqual([
            { paraId: '11111111', done: true },
            { paraId: '22222222', paraIdParent: '33333333' },
            { paraId: '0000abCD', done: false },
        ]);
        expect(ids('<x:commentId x:paraId="0000abCD" x:durableId="0012CdEF"/>').entries).toEqual([
            { paraId: '0000abCD', durableId: '0012CdEF' },
        ]);
    });

    it('按持久标识读取日期和占位开关，两层扩展列表均可省略', () => {
        const part =
            extensible(`<x:commentExtensible x:durableId="12345678" x:dateUtc="2025-01-02T03:04:00Z" x:intelligentPlaceholder="0"/>
            <x:commentExtensible x:durableId="22222222" x:intelligentPlaceholder="on"/>
            <x:commentExtensible x:durableId="33333333"/>`);
        expect(part.extLst).toBeUndefined();
        expect(part.entries).toStrictEqual([
            {
                durableId: '12345678',
                dateUtc: '2025-01-02T03:04:00Z',
                intelligentPlaceholder: false,
            },
            { durableId: '22222222', intelligentPlaceholder: true },
            { durableId: '33333333' },
        ]);
    });

    it('根与条目各自区分空扩展列表和省略', () => {
        const part =
            extensible(`<x:commentExtensible x:durableId="12345678"><x:extLst/></x:commentExtensible>
            <x:commentExtensible x:durableId="22222222"/><x:extLst/>`);
        expect(part.extLst).toEqual([]);
        expect(part.entries[0]?.extLst).toEqual([]);
        expect(part.entries[1]?.extLst).toBeUndefined();
    });

    it('两层未知扩展按序保留 w16:uri 与独立的完整节点', () => {
        const entry = '<e:ext e:uri="urn:entry"><x:commentExtensible/></e:ext>';
        const first = '<e:ext e:uri="  urn:first \t\n id  "><p:data>甲&amp;乙</p:data></e:ext>';
        const second = '<e:ext uri="ignored" x:uri="ignored"><p:other/></e:ext>';
        const part = extensible(`<x:commentExtensible x:durableId="12345678">
            <x:extLst>${entry}</x:extLst>
        </x:commentExtensible><x:extLst>${first}${second}</x:extLst>`);
        const extensions = part.entries[0]?.extLst;
        expect(extensions).toMatchObject([{ type: 'unknown', uri: 'urn:entry' }]);
        expect(extensions?.[0]?.node.rawStr()).toBe(entry);
        expect(extensions?.[0]?.node.parent).toBeUndefined();
        expect(part.extLst).toMatchObject([
            { type: 'unknown', uri: 'urn:first id' },
            { type: 'unknown', uri: undefined },
        ]);
        expect(part.extLst?.map(({ node }) => node.rawStr())).toEqual([first, second]);
        const node = part.extLst?.[0]?.node;
        expect(node?.parent).toBeUndefined();
        expect(node?.child('data', W14_NS)?.text()).toBe('甲&乙');
        expect(part.xmlDocument().findFirst('ext', W16_NS)?.rawStr()).toBe(entry);
    });

    it('扩展项子元素数量不为 1 或扩展列表含宿主命名空间非法元素时报错', () => {
        for (const xml of [
            '<x:extLst><e:ext/></x:extLst>',
            '<x:extLst><e:ext><p:a/><p:b/></e:ext></x:extLst>',
            '<x:extLst><x:ext><p:a/></x:ext></x:extLst>',
            '<x:commentExtensible x:durableId="12345678"><x:extLst><x:ext><p:a/></x:ext></x:extLst></x:commentExtensible>',
            '<x:commentExtensible x:durableId="12345678"><x:extLst><e:ext/></x:extLst></x:commentExtensible>',
        ]) {
            expect(() => extensible(xml)).toThrowError(
                expect.objectContaining({ code: 'INVALID_COMMENTS_EXTENSIBLE' }),
            );
        }
    });

    it('人员可重名，允许空字符串和自定义提供方', () => {
        expect(
            people(`<x:person x:author="甲"/><x:person x:author="甲">
            <x:presenceInfo x:providerId="custom" x:userId=""/></x:person><x:person x:author=""/>`)
                .people,
        ).toStrictEqual([
            { author: '甲' },
            { author: '甲', presenceInfo: { providerId: 'custom', userId: '' } },
            { author: '' },
        ]);
    });
});

describe.each([
    [
        'INVALID_COMMENTS',
        comments,
        [
            '<x:comment/>',
            '<x:comment id="1"/>',
            '<x:comment x:id="1.5"/>',
            '<x:comment x:id="1" x:date="2025-02-29T00:00:00"/>',
            '<x:comment x:id="1"><x:p p:paraId="ZZZZZZZZ"/></x:comment>',
            '<x:comment x:id="1"><x:r/></x:comment>',
            '<x:comment x:id="1"><x:sectPr/></x:comment>',
            '<x:comment x:id="1"><x:comment x:id="2"/></x:comment>',
        ],
    ],
    [
        'INVALID_COMMENTS_EXTENDED',
        extended,
        [
            '<x:commentEx/>',
            '<x:commentEx x:paraId="ZZZZZZZZ"/>',
            '<x:commentEx x:paraId="12345678" x:paraIdParent="0000"/>',
            '<x:commentEx x:paraId="12345678" x:done=""/>',
            '<x:commentEx x:paraId="12345678"><x:other/></x:commentEx>',
        ],
    ],
    [
        'INVALID_COMMENTS_IDS',
        ids,
        [
            '<x:commentId x:durableId="12345678"/>',
            '<x:commentId x:paraId="12345678"/>',
            '<x:commentId x:paraId="12345678" x:durableId="GGGGGGGG"/>',
            '<x:commentId x:paraId="123456789" x:durableId="12345678"/>',
        ],
    ],
    [
        'INVALID_COMMENTS_EXTENSIBLE',
        extensible,
        [
            '<x:commentExtensible/>',
            '<x:commentExtensible x:durableId="1234"/>',
            '<x:commentExtensible x:durableId="12345678" x:dateUtc="bad"/>',
            '<x:commentExtensible x:durableId="12345678" x:intelligentPlaceholder="yes"/>',
            '<x:extLst/><x:commentExtensible x:durableId="12345678"/>',
            '<x:extLst/><x:extLst/>',
            '<x:extLst><e:other/></x:extLst>',
            '<x:commentExtensible x:durableId="12345678"><x:extLst/><x:extLst/></x:commentExtensible>',
        ],
    ],
    [
        'INVALID_PEOPLE',
        people,
        [
            '<x:person author="a"/>',
            '<x:person x:author="a"><x:presenceInfo x:providerId="None"/></x:person>',
            '<x:person x:author="a"><x:presenceInfo x:userId="a"/></x:person>',
            '<x:person x:author="a"><x:presenceInfo x:providerId="None" x:userId="a"/><x:presenceInfo x:providerId="None" x:userId="a"/></x:person>',
        ],
    ],
] as const)('批注声明错误 %s', (code, parse, cases) => {
    it.each([...cases, '<x:unknown/>'])('拒绝非法结构或属性 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                name: 'DocxError',
                code,
                path: '/word/data.xml',
            }),
        );
    });
});
