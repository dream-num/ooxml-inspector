import { DRAWINGML_MAIN_NS, DrawingMlError } from '@ooxml-inspector/drawingml';
import { describe, expect, it } from 'vitest';
import { PRESENTATION_NS } from '../../../src/common/namespace.js';
import { parseHandoutMasterPart } from '../../../src/parts/handout-master/index.js';
import { parseNotesMasterPart } from '../../../src/parts/notes-master/index.js';
import { parsePresentationPart } from '../../../src/parts/presentation/index.js';
import { parseSlideLayoutPart } from '../../../src/parts/slide-layout/index.js';
import { parseSlideMasterPart } from '../../../src/parts/slide-master/index.js';
import { canvas, part, requiredMaster, xml } from '../layout-master.js';

const uri = '{EFAFB233-063F-42B5-8137-9DF3F51BA10A}';
const notes = '{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}';
const color = '<g:clr><d:schemeClr val="accent3"/></g:clr>';
const nested = '<g:extLst><t:ext uri="other"><g:data/></t:ext></g:extLst>';
const guide = `<g:guide id="1">${color}</g:guide>`;
function ext(content: string, id = uri) {
    return `<p:ext uri="${id}" xmlns:g="http://schemas.microsoft.com/office/powerpoint/2012/main" xmlns:t="${PRESENTATION_NS}" xmlns:d="${DRAWINGML_MAIN_NS}">${content}</p:ext>`;
}
function list(body: string, id = uri) {
    return ext(`<g:sldGuideLst>${body}</g:sldGuideLst>`, id);
}
function presentation(entries: string, strict = false) {
    return parsePresentationPart(
        part(
            xml(
                'presentation',
                `<p:notesSz cx="1" cy="1"/><p:extLst>${entries}</p:extLst>`,
                '',
                strict,
            ),
        ),
    );
}
describe('扩展参考线', () => {
    it.each([true, false])(
        '按类型和顺序保留空列表、重复标识、显式值与嵌套扩展 strict=%s',
        (strict) => {
            const second = `<g:guide id="1" orient="vert" name="" pos="-120" userDrawn="0">${color}${nested}</g:guide>`;
            const { extLst } = presentation(
                ext('<g:notesGuideLst/>', notes) + list(guide + second + nested, uri.toLowerCase()),
                strict,
            );
            expect(extLst[0]).toStrictEqual({
                type: 'notesGuideLst',
                uri: notes,
                guide: [],
                extLst: [],
            });
            const item = extLst[1];
            if (item?.type !== 'sldGuideLst') expect.fail('缺少扩展参考线');
            expect(item.uri).toBe(uri.toLowerCase());
            expect(item.guide).toMatchObject([
                {
                    id: 1,
                    orient: undefined,
                    pos: undefined,
                    name: undefined,
                    userDrawn: undefined,
                    clr: { type: 'schemeClr', val: 'accent3' },
                },
                { id: 1, orient: 'vert', pos: -120, name: '', userDrawn: false },
            ]);
            expect(item.extLst[0]?.node.children()[0]?.name).toBe('data');
            expect(item.guide[1]?.extLst[0]?.node.children()[0]?.name).toBe('data');
        },
    );
    it.each([
        ['sldLayout', parseSlideLayoutPart, '{DCECCB84-F9BA-43D5-87BE-67443E8EF086}'],
        ['sldMaster', parseSlideMasterPart, '{27BBF7A9-308A-43DC-89C8-2F10F3537804}'],
        ['handoutMaster', parseHandoutMasterPart, '{56416CCD-93CA-4268-BC5B-53C4BB910035}'],
        ['notesMaster', parseNotesMasterPart, '{620B2872-D7B9-4A21-9093-7833F8D536E1}'],
    ] as const)('%s 仅识别对应根级 URI 并保留 mod', (name, read, id) => {
        const prefix = name === 'sldLayout' ? canvas : requiredMaster;
        const model = read(
            part(
                xml(name, `${prefix}<p:extLst mod="0">${list(guide)}${list(guide, id)}</p:extLst>`),
            ),
        );
        expect(model.extLstMod).toBe(false);
        expect(model.extLst).toMatchObject([
            { type: 'unknown', uri },
            { type: 'sldGuideLst', uri: id, guide: [{ id: 1 }] },
        ]);
    });
    it.each([
        ext(''),
        ext('<g:notesGuideLst/>'),
        ext('<p:sldGuideLst/>'),
        ext('<g:sldGuideLst/><g:sldGuideLst/>'),
        list(nested + guide),
        list(nested + nested),
        list('<g:unknown/>'),
        list('<g:guide id="1"/>'),
        list(`<g:guide>${color}</g:guide>`),
        list(guide.replace('id="1"', 'id="-1"')),
        list(guide.replace('id="1"', 'id="4294967296"')),
        list(guide.replace('id="1"', 'id="1" orient="v"')),
        list(guide.replace('id="1"', 'id="1" userDrawn="x"')),
        list(guide.replace(color, nested + color)),
        list(guide.replace(color, color + color)),
        list(guide.replace(color, color + nested + nested)),
    ])('拒绝非法载荷 %#', (entry) => {
        expect(() => presentation(entry)).toThrow(
            expect.objectContaining({ code: 'INVALID_PRESENTATION', path: '/test.xml' }),
        );
    });
    it.each([guide.replace(color, '<g:clr/>'), guide.replace('id="1"', 'id="1" pos="2147483648"')])(
        '颜色和位置错误保留 DrawingML 原因 %#',
        (item) => {
            expect(() => presentation(list(item))).toThrow(
                expect.objectContaining({
                    code: 'INVALID_PRESENTATION',
                    cause: expect.any(DrawingMlError),
                }),
            );
        },
    );
});
