import { XmlDocument, XmlError } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { openDocument } from '../../src/index.js';
import { inline, namespaces, picture, relNs, strictRelNs } from '../drawing.js';
import { documentXml, makePackage, office, strictOffice, strictWord, word } from '../package.js';

const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const w15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const cid = 'http://schemas.microsoft.com/office/word/2016/wordml/cid';
const cex = 'http://schemas.microsoft.com/office/word/2018/wordml/cex';
const types = {
    comments: `${relNs}/comments`,
    commentsExtended: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
    commentsIds: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
    commentsExtensible:
        'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
    people: 'http://schemas.microsoft.com/office/2011/relationships/people',
};
type Kind = keyof typeof types;

function rel(id: string, type: string, target = '../data/review.xml') {
    const mode = target.startsWith('https:') ? 'TargetMode="External"' : '';
    return `<Relationship Id="${id}" Type="${type}" Target="${target}" ${mode}/>`;
}

function open(rels: string, files: Record<string, string> = {}, body = '', strict = false) {
    return openDocument(
        makePackage({
            relationships: rel('main', strict ? strictOffice : office, 'word/document.xml'),
            xml: documentXml(
                `<w:body>${body}</w:body>`,
                `xmlns:p="${w14}"`,
                strict ? strictWord : word,
            ),
            entries: {
                'word/_rels/document.xml.rels': strToU8(
                    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
                ),
                ...Object.fromEntries(
                    Object.entries(files).map(([path, xml]) => [path, strToU8(xml)]),
                ),
            },
        }),
    );
}

afterEach(() => vi.restoreAllMocks());

describe.each([
    ['comments', 'INVALID_COMMENTS', 'comments', word],
    ['commentsExtended', 'INVALID_COMMENTS_EXTENDED', 'commentsEx', w15],
    ['commentsIds', 'INVALID_COMMENTS_IDS', 'commentsIds', cid],
    ['commentsExtensible', 'INVALID_COMMENTS_EXTENSIBLE', 'commentsExtensible', cex],
    ['people', 'INVALID_PEOPLE', 'people', w15],
] as const)('按需读取 %s', (kind, code, root, ns) => {
    const type = types[kind];
    const path = 'data/review.xml';
    const files = { [path]: `<${root} xmlns="${ns}"/>` };
    const error = (file: string) =>
        expect.objectContaining({ name: 'DocxError', code, path: `/${file}` });

    it('无关系时即使有文件也返回并缓存 undefined', () => {
        const doc = open('', files);
        const spy = vi.spyOn(doc.rawPart, 'relationships');
        expect(doc.parts[kind]()).toBeUndefined();
        expect(doc.parts[kind]()).toBeUndefined();
        expect(spy).toHaveBeenCalledTimes(1);
    });

    it('重复、外部与悬空关系在访问时抛出对应错误', () => {
        const duplicate = open(rel('a', type) + rel('b', type), files);
        const external = open(rel('a', type, 'https://example.org/review.xml'));
        const missing = open(rel('a', type));
        expect(() => duplicate.parts[kind]()).toThrowError(error('word/document.xml'));
        expect(() => external.parts[kind]()).toThrowError(error('word/document.xml'));
        expect(() => missing.parts[kind]()).toThrowError(error(path));
    });

    it('失败可重试，成功后缓存模型与独立 XML Tree', () => {
        const doc = open(rel('review', type), files);
        const target = doc.rawPackage.part(path);
        if (!target) throw new Error('测试包缺少目标');
        const spy = vi
            .spyOn(target, 'bytes')
            .mockReturnValueOnce(strToU8(`<${root} xmlns="urn:wrong"/>`))
            .mockReturnValueOnce(strToU8(`<wrong xmlns="${ns}"/>`))
            .mockReturnValueOnce(strToU8(`<${root} xmlns="${ns}">`));
        const tree = vi.spyOn(XmlDocument, 'parseBytes');
        expect(doc.diagnostics()).toEqual([]);
        expect(spy).not.toHaveBeenCalled();
        expect(() => doc.parts[kind]()).toThrowError(error(path));
        expect(() => doc.parts[kind]()).toThrowError(error(path));
        expect(() => doc.parts[kind]()).toThrowError(XmlError);
        expect(doc.diagnostics()).toEqual([]);
        const part = doc.parts[kind]();
        if (!part) throw new Error('缺少批注相关 Part');
        expect(part.rawPart).toBe(target);
        expect(part.path).toBe(`/${path}`);
        expect(part.diagnostics).toEqual([]);
        expect(doc.parts[kind]()).toBe(part);
        expect(spy).toHaveBeenCalledTimes(4);
        expect(tree).not.toHaveBeenCalled();
        target.bytes().fill(0);
        expect(part.xmlDocument().root.name).toBe(root);
        expect(part.xmlDocument()).toBe(part.xmlDocument());
        expect(tree).toHaveBeenCalledTimes(1);
    });
});

describe('批注锚点与线程声明', () => {
    it('读取未知批注扩展时不构建整份 Part 的 XML Tree', () => {
        const ext = '<w16:ext w16:uri=" urn:test "><data/></w16:ext>';
        const doc = open(rel('review', types.commentsExtensible), {
            'data/review.xml': `<x:commentsExtensible xmlns:x="${cex}" xmlns:w16="http://schemas.microsoft.com/office/word/2018/wordml">
                <x:extLst>${ext}</x:extLst>
            </x:commentsExtensible>`,
        });
        const tree = vi.spyOn(XmlDocument, 'parseBytes');
        const part = doc.parts.commentsExtensible();
        expect(part?.extLst?.[0]?.uri).toBe('urn:test');
        expect(part?.extLst?.[0]?.node.rawStr()).toBe(ext);
        expect(tree).not.toHaveBeenCalled();
        expect(part?.xmlDocument().findFirst('ext')?.rawStr()).toBe(ext);
        expect(tree).toHaveBeenCalledTimes(1);
    });

    it.each([false, true])('按主文档变体选择批注关系，四份扩展独立加载，Strict=%s', (strict) => {
        const ns = strict ? strictWord : word;
        const files = {
            comments: `<w:comments xmlns:w="${ns}" xmlns:p="${w14}">
                <w:comment w:id="0" w:author="a" w:initials="A" w:date="2025-01-02T11:04:00Z"><w:p p:paraId="11111111"/></w:comment>
                <w:comment w:id="1" w:author="b"><w:p p:paraId="22222222"/></w:comment>
            </w:comments>`,
            commentsExtended: `<x:commentsEx xmlns:x="${w15}"><x:commentEx x:paraId="11111111" x:done="1"/><x:commentEx x:paraId="22222222" x:paraIdParent="11111111"/></x:commentsEx>`,
            commentsIds: `<x:commentsIds xmlns:x="${cid}"><x:commentId x:paraId="22222222" x:durableId="23456789"/></x:commentsIds>`,
            commentsExtensible: `<x:commentsExtensible xmlns:x="${cex}"><x:commentExtensible x:durableId="23456789" x:dateUtc="2025-01-02T03:05:00Z"/></x:commentsExtensible>`,
            people: `<x:people xmlns:x="${w15}"><x:person x:author="a"><x:presenceInfo x:providerId="None" x:userId="a"/></x:person></x:people>`,
        };
        const kinds = Object.keys(files) as Kind[];
        const rels = kinds
            .map((k) =>
                rel(
                    k,
                    strict && k === 'comments' ? `${strictRelNs}/comments` : types[k],
                    `../data/${k}.xml`,
                ),
            )
            .join('');
        const doc = open(
            rels + rel('other', strict ? types.comments : `${strictRelNs}/comments`),
            Object.fromEntries(kinds.map((k) => [`data/${k}.xml`, files[k]])),
            '<w:p><w:r><w:commentReference w:id="7"/></w:r></w:p>',
            strict,
        );
        const target = doc.rawPackage.part('data/comments.xml');
        if (!target) throw new Error('缺少批注');
        const spy = vi.spyOn(target, 'bytes');
        expect(doc.parts.commentsExtended()?.entries).toStrictEqual([
            { paraId: '11111111', done: true },
            { paraId: '22222222', paraIdParent: '11111111' },
        ]);
        expect(doc.parts.commentsIds()?.entries).toEqual([
            { paraId: '22222222', durableId: '23456789' },
        ]);
        expect(doc.parts.commentsExtensible()?.entries).toEqual([
            { durableId: '23456789', dateUtc: '2025-01-02T03:05:00Z' },
        ]);
        expect(doc.parts.people()?.people).toEqual([
            { author: 'a', presenceInfo: { providerId: 'None', userId: 'a' } },
        ]);
        expect(spy).not.toHaveBeenCalled();
        expect(doc.parts.comments()?.comments).toMatchObject([
            { id: '0', author: 'a', initials: 'A', date: '2025-01-02T11:04:00Z' },
            { id: '1', author: 'b' },
        ]);
        expect(doc.diagnostics()).toEqual([]);
    });

    it('批注绘图的非致命诊断仅在成功加载后按路径聚合一次', () => {
        const payload = picture().replace(
            '</pic:spPr>',
            `<a:extLst><a:ext uri="{91240B29-F687-4F45-9708-019B960494DF}">
            <x:hiddenLine xmlns:x="http://schemas.microsoft.com/office/drawing/2010/main"><a:grpFill/></x:hiddenLine>
            </a:ext></a:extLst></pic:spPr>`,
        );
        const doc = open(rel('c', types.comments), {
            'data/review.xml': `<w:comments xmlns:w="${word}" ${namespaces()}><w:comment w:id="0">
                <w:p><w:r><w:drawing>${inline(payload)}</w:drawing></w:r></w:p></w:comment></w:comments>`,
        });
        expect(doc.diagnostics()).toEqual([]);
        const part = doc.parts.comments();
        expect(part?.diagnostics).toMatchObject([
            { code: 'UNEXPECTED_ELEMENT', path: '/data/review.xml' },
        ]);
        expect(doc.parts.comments()).toBe(part);
        expect(doc.diagnostics()).toEqual(part?.diagnostics);
        expect(doc.parts.embeddedPictures()).toEqual([]);
    });

    it.each([false, true])(
        '正文、单元格和页眉页脚保留锚点，门面只包装段落和表格，Strict=%s',
        (strict) => {
            const ns = strict ? strictWord : word;
            const base = strict ? strictRelNs : relNs;
            const start = '<w:commentRangeStart w:id="-02" w:displacedByCustomXml="prev"/>';
            const end = '<w:commentRangeEnd w:id="-02"/>';
            const run =
                '<w:r><w:t>甲</w:t><w:commentReference w:id="-02"/><w:annotationRef/></w:r>';
            const content = `${start}${run}${end}`;
            const blocks = `${start}<w:p>${content}</w:p>${end}`;
            const doc = open(
                rel('h', `${base}/header`, 'h.xml') + rel('f', `${base}/footer`, 'f.xml'),
                {
                    'word/h.xml': `<w:hdr xmlns:w="${ns}">${blocks}</w:hdr>`,
                    'word/f.xml': `<w:ftr xmlns:w="${ns}">${blocks}</w:ftr>`,
                },
                `${blocks}<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>${blocks}</w:tc></w:tr></w:tbl>
            <w:p p:paraId="0000AbCd" p:textId="77777777"><w:hyperlink>${content}</w:hyperlink>
            <w:fldSimple w:instr=" PAGE ">${content}</w:fldSimple><w:commentRangeEnd w:id="9"/></w:p><w:sectPr/>`,
                strict,
            );
            expect(doc.blocks().map((b) => b.kind)).toEqual(['paragraph', 'table', 'paragraph']);
            expect(doc.paragraphs()).toHaveLength(2);
            expect(doc.tables()).toHaveLength(1);
            expect(doc.text()).toBe('甲\n甲甲');
            expect(doc.sections()).toHaveLength(1);
            const cell = doc.tables()[0]?.rows()[0]?.cells()[0];
            expect(cell?.blocks().map((b) => b.kind)).toEqual(['paragraph']);
            expect(cell?.text()).toBe('甲');
            const first = { type: 'commentRangeStart', id: '-02', displacedByCustomXml: 'prev' };
            const last = { type: 'commentRangeEnd', id: '-02' };
            const items = [
                first,
                {
                    type: 'run',
                    run: {
                        content: [
                            { text: '甲' },
                            { type: 'commentReference', id: '-02' },
                            { type: 'annotationRef' },
                        ],
                    },
                },
                last,
            ];
            for (const partBlocks of [
                doc.parts.document.body?.blocks.slice(0, 3),
                cell?.partModel.blocks,
                doc.parts.header('h').blocks,
                doc.parts.footer('f').blocks,
            ]) {
                expect(partBlocks).toMatchObject([
                    first,
                    { type: 'paragraph', paragraph: { content: items } },
                    last,
                ]);
            }
            expect(doc.paragraphs()[1]?.partModel).toMatchObject({
                paraId: '0000AbCd',
                textId: '77777777',
                content: [
                    { type: 'hyperlink', content: items },
                    { type: 'simpleField', content: items },
                    { type: 'commentRangeEnd', id: '9' },
                ],
            });
        },
    );

    it.each([
        '<w:commentRangeStart/>',
        '<w:p><w:commentRangeEnd w:id="bad"/></w:p>',
        '<w:commentRangeEnd w:id="1" w:displacedByCustomXml="previous"/>',
        '<w:p><w:r><w:commentReference/></w:r></w:p>',
        '<w:p><w:r><w:commentReference w:id="1.0"/></w:r></w:p>',
        '<w:p><w:r><w:commentRangeStart w:id="1"/></w:r></w:p>',
        '<w:p><w:r><w:annotationRef><w:t/></w:annotationRef></w:r></w:p>',
        '<w:p p:paraId="1234"/>',
        '<w:p p:textId="GGGGGGGG"/>',
        '<w:sectPr/><w:commentRangeEnd w:id="1"/>',
    ])('锚点结构和段落标识错误使用宿主错误码 %s', (body) => {
        expect(() => open('', {}, body)).toThrowError(
            expect.objectContaining({
                name: 'DocxError',
                code: 'INVALID_DOCUMENT',
                path: '/word/document.xml',
            }),
        );
    });
});
