import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { describe, expect, it } from 'vitest';
import {
    parseLegacyCommentAuthorsPart,
    parseLegacyCommentsPart,
} from '../../../src/parts/legacy-comments/index.js';
import { part, xml } from '../layout-master.js';

const pos = '<p:pos x="3472" y="1558"/>';
const text = '<p:text> a &amp; b&#10; </p:text>';
const cm = (content: string, attrs = 'authorId="0" idx="1"') => `<p:cm ${attrs}>${content}</p:cm>`;
const author = 'id="0" name=" A " initials="" lastIdx="2" clrIdx="4294967295"';

describe('传统批注', () => {
    it.each([true, false])('区分省略与空值，不按键去重或推断作者 strict=%s', (strict) => {
        const source = part(
            xml(
                'cmLst',
                cm(
                    `${pos + text}<p:extLst mod="0"><p:ext uri=" x "><p:future/></p:ext></p:extLst>`,
                    'authorId="0" idx="1" dt="2007-10-23T09:14:49.723"',
                ) + cm('<p:pos x="-1pt" y="0"/><p:text/>'),
                '',
                strict,
            ),
        );
        const model = parseLegacyCommentsPart(source);
        expect(model.rawPart).toBe(source);
        expect(model.xmlDocument()).toBe(model.xmlDocument());
        expect(model.comments).toMatchObject([
            {
                authorId: 0,
                idx: 1,
                dt: '2007-10-23T09:14:49.723',
                pos: { x: 3472, y: 1558 },
                text: ' a & b\n ',
                extLstMod: false,
                extLst: [{ type: 'unknown', uri: 'x', node: { name: 'ext' } }],
            },
            {
                authorId: 0,
                idx: 1,
                dt: undefined,
                pos: { x: '-1pt', y: 0 },
                text: '',
                extLstMod: undefined,
                extLst: undefined,
            },
        ]);
        const authors = parseLegacyCommentAuthorsPart(
            part(
                xml(
                    'cmAuthorLst',
                    `<p:cmAuthor ${author}/><p:cmAuthor ${author}><p:extLst/></p:cmAuthor>`,
                    '',
                    strict,
                ),
            ),
        );
        expect(authors.authors).toStrictEqual(
            [undefined, []].map((extLst) => ({
                id: 0,
                name: ' A ',
                initials: '',
                lastIdx: 2,
                clrIdx: 4294967295,
                extLst,
            })),
        );
    });
    it('区分省略与空扩展容器', () => {
        const { comments } = parseLegacyCommentsPart(
            part(xml('cmLst', cm(pos + text) + cm(`${pos + text}<p:extLst/>`))),
        );
        expect(comments.map((c) => c.extLst)).toStrictEqual([undefined, []]);
        expect(comments.map((c) => c.extLstMod)).toStrictEqual([undefined, undefined]);
    });
    it('保留空表', () => {
        expect(parseLegacyCommentsPart(part(xml('cmLst', ''))).comments).toEqual([]);
        expect(parseLegacyCommentAuthorsPart(part(xml('cmAuthorLst', ''))).authors).toEqual([]);
    });
    it.each([
        cm(text),
        cm(pos),
        cm(text + pos),
        cm(pos + text + text),
        cm(`${pos}<p:text><p:r/></p:text>`),
        cm(pos + text, 'authorId="1"'),
        cm(pos + text, 'idx="1"'),
        cm(pos + text, 'idx="-1" authorId="2"'),
        cm(pos + text, 'idx="1" authorId="0" dt="2023-02-29T10:00:00Z"'),
        cm(`${pos + text}<p:extLst mod="bad"/>`),
        '<p:cmAuthor/>',
    ])('拒绝损坏的传统批注 %#', (body) => {
        expect(() => parseLegacyCommentsPart(part(xml('cmLst', body)))).toThrowError(
            expect.objectContaining({ code: 'INVALID_COMMENTS', path: '/test.xml' }),
        );
    });
    it('包装坐标错误', () => {
        expect(() =>
            parseLegacyCommentsPart(part(xml('cmLst', cm(`<p:pos x="x" y="0"/>${text}`)))),
        ).toThrowError(
            expect.objectContaining({
                code: 'INVALID_COMMENTS',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
    it.each([
        author.replace('initials=""', ''),
        author.replace('4294967295', '4294967296'),
        author.replace('lastIdx="2"', 'lastIdx="x"'),
    ])('拒绝缺失或非法作者属性 %#', (attrs) => {
        expect(() =>
            parseLegacyCommentAuthorsPart(part(xml('cmAuthorLst', `<p:cmAuthor ${attrs}/>`))),
        ).toThrowError(
            expect.objectContaining({ code: 'INVALID_COMMENT_AUTHORS', path: '/test.xml' }),
        );
    });
});

it.each([
    '<p:cm/>',
    `<p:cmAuthor ${author}><p:extLst mod="false"/></p:cmAuthor>`,
    `<p:cmAuthor ${author}><p:extLst/><p:extLst/></p:cmAuthor>`,
])('拒绝错误的作者表子元素或扩展容器 %#', (body) => {
    expect(() => parseLegacyCommentAuthorsPart(part(xml('cmAuthorLst', body)))).toThrowError(
        expect.objectContaining({ code: 'INVALID_COMMENT_AUTHORS', path: '/test.xml' }),
    );
});
