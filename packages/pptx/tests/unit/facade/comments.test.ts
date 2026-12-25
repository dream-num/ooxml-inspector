import { DRAWINGML_MAIN_NS } from '@ooxml-inspector/drawingml';
import { strToU8 } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { P188_NS } from '../../../src/common/namespace.js';
import { PptxError } from '../../../src/index.js';
import { canvas, xml } from '../layout-master.js';
import { deck, rel, rels } from './slide-deck.js';

const modernRel = 'http://schemas.microsoft.com/office/2018/10/relationships';
const guid = '{ABCDEF00-0000-4000-8000-000000000001}';
const other = '{ABCDEF00-0000-4000-8000-000000000002}';
const created = '2024-02-29T23:59:59.123456-05:30';
const author = `<author id="${guid.toLowerCase()}" name="甲" userId="a" providerId="local"/>`;
const legacyAuthor = '<p:cmAuthor id="7" name="乙" initials="" lastIdx="5" clrIdx="0"/>';
const legacy = `<p:cm authorId="7" idx="5" dt="${created}"><p:pos x="3472" y="1558"/><p:text> a &amp; b </p:text></p:cm>`;
const attrs = (n: number, authorId = guid) =>
    `id="{00000000-0000-4000-8000-00000000000${n}}" authorId="${authorId}" created="${created}"`;
const thread = `<cm ${attrs(1)} title="讨论" status="resolved" complete="50%">
    <pos x="-1" y="0"/>
    <replyLst>
        <reply ${attrs(2, other)}/>
        <reply ${attrs(3)} status="closed"><txBody><a:bodyPr/><a:p/></txBody></reply>
    </replyLst>
    <txBody><a:bodyPr/><a:p><a:r><a:t>甲</a:t></a:r></a:p><a:p><a:r><a:t>乙</a:t></a:r></a:p></txBody>
</cm>`;

function commentsDeck(options: {
    authors?: string;
    legacyAuthors?: string;
    legacyComments?: string;
    modernComments?: string[];
}) {
    const extraParts: Record<string, Uint8Array> = {};
    let mainRels = rel('first', 'slide', 'pages/one.xml') + rel('second', 'slide', 'second.xml');
    let slideRels = '';
    let refs = '';
    if (options.authors !== undefined) {
        mainRels += rel('a', 'authors', 'authors.xml', false, modernRel);
        extraParts['authors.xml'] = strToU8(
            `<authorLst xmlns="${P188_NS}">${options.authors}</authorLst>`,
        );
    }
    if (options.legacyAuthors !== undefined) {
        mainRels += rel('l', 'commentAuthors', 'commentAuthors.xml');
        extraParts['commentAuthors.xml'] = strToU8(xml('cmAuthorLst', options.legacyAuthors));
    }
    if (options.legacyComments !== undefined) {
        slideRels += rel('l', 'comments', '../legacy.xml');
        extraParts['legacy.xml'] = strToU8(xml('cmLst', options.legacyComments));
    }
    for (const [i, body] of (options.modernComments ?? []).entries()) {
        const id = `m${i}`;
        refs += `<p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><c:commentRel r:id="${id}"/></p:ext>`;
        // 关系表与显式引用顺序相反，验证汇总以幻灯片中的引用为准。
        slideRels = rel(id, 'comments', `../${id}.xml`, false, modernRel) + slideRels;
        extraParts[`${id}.xml`] = strToU8(
            `<cmLst xmlns="${P188_NS}" xmlns:a="${DRAWINGML_MAIN_NS}">${body}</cmLst>`,
        );
    }
    extraParts['_rels/deck.xml.rels'] = rels(mainRels);
    extraParts['pages/_rels/one.xml.rels'] = rels(slideRels);
    const pres = deck({
        first: strToU8(xml('sld', `${canvas}<p:extLst xmlns:c="${P188_NS}">${refs}</p:extLst>`)),
        extraParts,
    });
    const slide = pres.slideAt(0);
    if (!slide) expect.fail('缺少幻灯片');
    return { pres, slide };
}

describe('批注作者查询', () => {
    it('现代 GUID 裁剪空白并忽略大小写，两种作者编号重复时均取首项', () => {
        const { pres } = commentsDeck({
            authors: author + author.replace(guid.toLowerCase(), guid).replace('甲', '丙'),
            legacyAuthors: legacyAuthor + legacyAuthor.replace('乙', '丁'),
        });
        expect(pres.diagnostics()).toEqual([]);
        expect(pres.author(` \t${guid} `)?.name).toBe('甲');
        expect(pres.author(guid.toLowerCase())).toBe(pres.parts.authors()?.authors[0]);
        expect(pres.author(other)).toBeUndefined();
        expect(pres.legacyCommentAuthor(7)?.name).toBe('乙');
        expect(pres.legacyCommentAuthor(7)).toBe(pres.parts.legacyCommentAuthors()?.authors[0]);
        expect(pres.legacyCommentAuthor(0)).toBeUndefined();
    });

    it.each([{}, { legacyComments: '', modernComments: [''] }])(
        '无批注时缓存空列表，不读取作者表 %#',
        (options) => {
            const { pres, slide } = commentsDeck({
                ...options,
                authors: '<author/>',
                legacyAuthors: '<p:cmAuthor/>',
            });
            const modernLoad = vi.spyOn(pres.parts, 'authors');
            const legacyLoad = vi.spyOn(pres.parts, 'legacyCommentAuthors');
            expect(pres.legacyCommentAuthor(7.5)).toBeUndefined();
            expect(slide.legacyComments()).toEqual([]);
            expect(slide.modernComments()).toEqual([]);
            expect(slide.legacyComments()).toBe(slide.legacyComments());
            expect(slide.modernComments()).toBe(slide.modernComments());
            expect(modernLoad).not.toHaveBeenCalled();
            expect(legacyLoad).not.toHaveBeenCalled();
        },
    );

    it('同页两类批注分别加载作者表，传统作者编号零有效', () => {
        const { pres, slide } = commentsDeck({
            authors: author,
            legacyAuthors: legacyAuthor.replace('id="7"', 'id="0"'),
            modernComments: [thread],
            legacyComments: legacy.replace('authorId="7"', 'authorId="0"'),
        });
        const modernLoad = vi.spyOn(pres.parts, 'authors');
        const legacyLoad = vi.spyOn(pres.parts, 'legacyCommentAuthors');
        expect(slide.legacyComments()[0]?.author.id).toBe(0);
        expect(pres.legacyCommentAuthor(0)?.name).toBe('乙');
        expect(modernLoad).not.toHaveBeenCalled();
        expect(slide.modernComments()[0]?.author?.name).toBe('甲');
        expect(legacyLoad).toHaveBeenCalledTimes(1);
        expect(modernLoad).toHaveBeenCalledTimes(1);
    });

    it('作者表解析失败原样透出，重新读取成功后才缓存作者索引与批注', () => {
        const { pres, slide } = commentsDeck({
            authors: author,
            legacyAuthors: legacyAuthor,
            modernComments: [thread],
            legacyComments: legacy,
        });
        const modernPart = pres.rawPackage.part('/authors.xml');
        const legacyPart = pres.rawPackage.part('/commentAuthors.xml');
        if (!modernPart || !legacyPart) expect.fail('缺少作者表');
        const modernRead = vi.spyOn(modernPart, 'bytes').mockReturnValueOnce(strToU8('<bad/>'));
        const legacyRead = vi.spyOn(legacyPart, 'bytes').mockReturnValueOnce(strToU8('<bad/>'));
        expect(() => slide.modernComments()).toThrow(
            expect.objectContaining({ code: 'INVALID_AUTHORS', path: modernPart.path }),
        );
        expect(() => slide.legacyComments()).toThrow(
            expect.objectContaining({ code: 'INVALID_COMMENT_AUTHORS', path: legacyPart.path }),
        );
        expect(slide.modernComments()[0]?.author?.name).toBe('甲');
        expect(slide.legacyComments()[0]?.author.name).toBe('乙');
        expect(pres.author(guid)).toBe(slide.modernComments()[0]?.author);
        expect(pres.legacyCommentAuthor(7)).toBe(slide.legacyComments()[0]?.author);
        expect(modernRead).toHaveBeenCalledTimes(2);
        expect(legacyRead).toHaveBeenCalledTimes(2);
    });
});

describe('传统批注门面', () => {
    it('按文档顺序关联作者，保留原始时间、坐标和文本', () => {
        const { pres, slide } = commentsDeck({
            legacyAuthors: legacyAuthor,
            legacyComments: `${legacy}<p:cm authorId="7" idx="1"><p:pos x="0" y="0"/><p:text/></p:cm>`,
        });
        const comments = slide.legacyComments();
        expect(slide.legacyComments()).toBe(comments);
        expect(comments).toMatchObject([
            {
                idx: 5,
                authorId: 7,
                author: { name: '乙' },
                createdAt: created,
                position: { x: 3472, y: 1558 },
                text: ' a & b ',
            },
            { idx: 1, createdAt: undefined, text: '' },
        ]);
        expect(comments[0]?.author).toBe(pres.legacyCommentAuthor(7));
        expect(comments[0]?.partModel).toBe(slide.parts.legacyComments()?.comments[0]);
    });

    it.each([{}, { legacyAuthors: '' }, { legacyAuthors: legacyAuthor }])(
        '缺表、空表或编号未命中时报告批注路径，重试不返回部分结果 %#',
        (options) => {
            const { pres, slide } = commentsDeck({
                ...options,
                legacyComments: legacy + legacy.replace('authorId="7"', 'authorId="8"'),
            });
            expect(pres.legacyCommentAuthor(8)).toBeUndefined();
            expect(slide.parts.legacyComments()?.comments).toHaveLength(2);
            const read = vi.fn(() => slide.legacyComments());
            for (let i = 0; i < 2; i++)
                expect(read).toThrow(
                    expect.objectContaining({ code: 'INVALID_COMMENTS', path: '/legacy.xml' }),
                );
            expect(read.mock.results[0]?.value).toBeInstanceOf(PptxError);
            expect(read.mock.results[1]?.value).not.toBe(read.mock.results[0]?.value);
        },
    );
});

describe('现代批注门面', () => {
    it('按显式引用和各 Part 内声明顺序汇总，独立关联回复作者并补全状态', () => {
        const { pres, slide } = commentsDeck({
            authors: author,
            modernComments: [
                `${thread}<cm ${attrs(4)} title="第二条"/>`,
                `<cm ${attrs(5, other)} title="第三条"/>`,
            ],
        });
        const comments = slide.modernComments();
        expect(slide.modernComments()).toBe(comments);
        expect(comments).toMatchObject([
            {
                title: '讨论',
                position: { x: -1, y: 0 },
                status: 'resolved',
                createdAt: created,
                authorId: guid,
                author: { name: '甲' },
                text: '甲\n乙',
                replies: [
                    {
                        authorId: other,
                        author: undefined,
                        status: 'active',
                        text: undefined,
                        createdAt: created,
                    },
                    { author: { name: '甲' }, status: 'closed', text: '' },
                ],
            },
            {
                title: '第二条',
                position: undefined,
                status: 'active',
                text: undefined,
                replies: [],
            },
            { title: '第三条', author: undefined },
        ]);
        const parts = slide.parts.modernComments();
        expect(comments[2]?.partModel).toBe(parts[1]?.comments[0]);
        expect(comments[1]?.partModel.status).toBeUndefined();
        expect(comments[0]?.replies[1]?.author).toBe(pres.author(guid));
        expect(comments[0]?.partModel.complete).toBe(50000);
        expect(comments[0]).not.toHaveProperty('complete');
    });

    it.each([{}, { authors: '' }])('缺少作者表或作者列表为空时仍保留批注与回复 %#', (options) => {
        const { pres, slide } = commentsDeck({ ...options, modernComments: [thread] });
        expect(pres.author(guid)).toBeUndefined();
        expect(slide.modernComments()).toMatchObject([
            { author: undefined, replies: [{ author: undefined }, { author: undefined }] },
        ]);
    });
});
