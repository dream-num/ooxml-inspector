import { DRAWINGML_MAIN_NS, DrawingMlError } from '@ooxml-inspector/drawingml';
import { describe, expect, it } from 'vitest';
import { P188_NS, PRESENTATION_NS } from '../../../src/common/namespace.js';
import { parseModernCommentsPart } from '../../../src/parts/modern-comments/index.js';
import { part, snapshot } from '../layout-master.js';
const id = '{AAAA0000-0000-4000-8000-000000000001}';
const author = '{ABCD0000-0000-4000-8000-000000000002}';
const created = '2024-02-29T23:59:59.123456-05:30';
const attrs = `id="${id}" authorId="${author}" created="${created}"`;
const cm = (body = '', extra = '') => `<cm ${attrs} ${extra}>${body}</cm>`;
const page = '<pc:docMk/><pc:sldMk sldId="256"/>';
const slide = `<pc:sldMkLst>${page}</pc:sldMkLst>`;
const pos = '<pos x="-1" y="0"/>';
const reply = `<reply ${attrs} status="closed"><extLst/></reply>`;
const comments = (body: string) =>
    parseModernCommentsPart(
        part(
            `<cmLst xmlns="${P188_NS}" xmlns:p="${PRESENTATION_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command" xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command">${body}</cmLst>`,
        ),
    );
describe('现代批注', () => {
    it('保留省略态、任务属性、回复和未知扩展', () => {
        const body = `${slide + pos}<replyLst>${reply}</replyLst><extLst><p:ext uri="x"><p:item/></p:ext></extLst>`;
        const model = comments(
            cm() +
                cm(
                    body,
                    `status="resolved" startDate="2025-01-01T24:00:00Z" dueDate="2025-02-01T00:00:00+14:00" title="" assignedTo=" ${author}  ${id} " complete="77.25%"`,
                ),
        );
        expect(model.comments).toMatchObject([
            {
                id,
                created,
                authorId: author,
                status: undefined,
                assignedTo: undefined,
                replyLst: undefined,
                complete: undefined,
                anchors: [],
                txBody: undefined,
                extLst: undefined,
            },
            {
                status: 'resolved',
                complete: 77250,
                title: '',
                assignedTo: [author, id],
                pos: { x: -1, y: 0 },
                startDate: '2025-01-01T24:00:00Z',
                dueDate: '2025-02-01T00:00:00+14:00',
                replyLst: [{ id, authorId: author, status: 'closed', extLst: [] }],
                extLst: [{ type: 'unknown', uri: 'x' }],
            },
        ]);
    });
    it('按共享类型的百分比词法保留超出正文范围的小数', () => {
        expect(comments(cm('', 'complete="100.01%"')).comments[0]?.complete).toBe(100010);
    });
    it('区分显式空列表和省略', () => {
        expect(comments('').comments).toEqual([]);
        expect(
            comments(cm('<unknownAnchor/><replyLst/>', 'assignedTo="" complete="0%"')).comments[0],
        ).toMatchObject({
            anchors: [{ type: 'unknownAnchor' }],
            replyLst: [],
            assignedTo: [],
            complete: 0,
        });
    });
    it('保留多个对象或文本锚点与上下文', () => {
        const shape = `<ac:spMk id="3" creationId="${id}"/>`;
        const object = `<ac:deMkLst>${page}${shape}</ac:deMkLst>`;
        const text = `<ac:txMkLst>${page}${shape}<ac:txMk cp="4" len="6"><ac:context hash="42"/></ac:txMk></ac:txMkLst>`;
        const model = comments(cm(object.repeat(2)) + cm(text));
        expect(model.comments[0]?.anchors).toHaveLength(2);
        expect(model.comments[1]?.anchors).toEqual([
            {
                type: 'txMkLst',
                monikers: [
                    { type: 'docMk' },
                    { type: 'sldMk', sldId: 256, cId: undefined },
                    { type: 'spMk', id: 3, creationId: id },
                    { type: 'txMk', cp: 4, len: 6, context: { hash: 42, len: undefined } },
                ],
            },
        ]);
    });
    it('按需生成独立 XML 快照', () => {
        snapshot(() => comments(cm(slide)), 'cmLst');
    });
    it('包装 DrawingML 错误', () => {
        expect(() => comments(cm('<pos x="oops"/>'))).toThrow(
            expect.objectContaining({
                code: 'INVALID_MODERN_COMMENTS',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
    it.each([
        '<other/>',
        '<cm/>',
        cm().replace(id, 'invalid'),
        cm().replace(author, 'invalid'),
        ...[
            'status="bad"',
            'complete="101%"',
            'complete="1000"',
            'assignedTo="other"',
            'startDate="bad"',
            'dueDate="bad"',
        ].map((a) => cm('', a)),
        ...[
            '0000-01-01T00:00:00',
            '2025-02-29T01:02:03',
            '2024-06-31T01:02:03',
            '2024-02-29T24:00:00.1Z',
            '2024-02-29T00:00:00+14:01',
        ].map((d) => cm().replace(created, d)),
        ...[
            slide + slide,
            `${slide}<unknownAnchor/>`,
            pos + slide,
            pos + pos,
            `<replyLst/>${pos}`,
            ...[slide, '<ac:deMkLst/>', '<ac:txMkLst/>', '<unknownAnchor/>'].map(
                (item) => `<replyLst><reply ${attrs}>${item}</reply></replyLst>`,
            ),
            '<replyLst><cm/></replyLst>',
            '<replyLst><reply/></replyLst>',
            '<extLst mod="1"/>',
            '<extLst/><extLst/>',
            '<txBody/>',
            '<ac:deMkLst><ac:spMk/></ac:deMkLst>',
            slide.replace('256', '255'),
            '<ac:txMkLst><ac:txMk cp="0"><ac:context/></ac:txMk></ac:txMkLst>',
        ].map((body) => cm(body)),
    ])('拒绝非法属性与结构 %#', (source) => {
        expect(() => comments(source)).toThrow(
            expect.objectContaining({ code: 'INVALID_MODERN_COMMENTS' }),
        );
    });
});
