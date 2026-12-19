import { describe, expect, it } from 'vitest';
import { PRESENTATION_NS } from '../../../src/common/namespace.js';
import { parsePresentationPart } from '../../../src/parts/presentation/index.js';
import { P14_NS } from '../../../src/parts/shared/p14.js';
import { part, xml } from '../layout-master.js';

const uri = '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}';
const id = '{585AB639-0869-EE42-94F0-29CEB58CDE57}';
const second = '{A7980ED3-AFA9-4B4C-9F2C-B8BF727FCD26}';
const empty = '<s:sldIdLst/>';
const slide = '<s:sldId id="256"/>';
const list = (body: string) => `<s:sectionLst>${body}</s:sectionLst>`;
const section = (body: string, guid = id) => `<s:section id="${guid}" name="">${body}</s:section>`;
function parse(body: string, strict = false, key = uri) {
    return parsePresentationPart(
        part(
            xml(
                'presentation',
                `<p:notesSz cx="1" cy="1"/><p:extLst><p:ext uri="${key}" xmlns:s="${P14_NS}" xmlns:t="${PRESENTATION_NS}">${body}</p:ext></p:extLst>`,
                '',
                strict,
            ),
        ),
    );
}
describe('演示文稿中的节', () => {
    it.each([true, false])('按顺序读取页标识、同名节、空节与嵌套扩展 strict=%s', (strict) => {
        const first = section(
            `<s:sldIdLst><s:sldId id="2147483647"/>${slide}</s:sldIdLst><s:extLst><t:ext uri="x"><s:test/></t:ext></s:extLst>`,
        );
        const model = parse(list(first + section(empty, second)), strict, uri.toLowerCase());
        expect(model.extLst).toMatchObject([
            {
                type: 'sectionLst',
                uri: uri.toLowerCase(),
                section: [
                    {
                        name: '',
                        id,
                        sldIdLst: [2147483647, 256],
                        extLst: [{ type: 'unknown', uri: 'x' }],
                    },
                    { name: '', id: second, sldIdLst: [], extLst: undefined },
                ],
            },
        ]);
        expect(model.diagnostics).toEqual([]);
    });
    it('原样保留小写 GUID 并记录词法诊断', () => {
        const raw = ` ${id.toLowerCase()} `;
        const model = parse(list(section(`${empty}<s:extLst/>`, raw)));
        expect(model.extLst).toMatchObject([{ section: [{ id: id.toLowerCase(), extLst: [] }] }]);
        expect(model.diagnostics).toMatchObject([
            {
                code: 'INVALID_VALUE',
                path: model.path,
                element: 'section',
                attribute: 'id',
                rawValue: raw,
            },
        ]);
    });
    it('未知 URI 不按节解析', () => {
        expect(parse(list(''), false, 'other').extLst).toMatchObject([
            { type: 'unknown', uri: 'other' },
        ]);
    });
    it.each([
        '',
        '<p:sectionLst/>',
        list(''),
        list('<s:other/>'),
        list(section(empty)).repeat(2),
        list(section(empty).replace(' name=""', '')),
        list(section(empty).replace(` id="${id}"`, '')),
        list(section(empty, 'abc')),
        list(section(empty, id.replace('58', 'ﬀ'))),
        list(section(empty).repeat(2)),
        list(section(empty) + section(empty, id.toLowerCase())),
        list(section('')),
        list(section(empty.repeat(2))),
        list(section(`<s:extLst/>${empty}`)),
        list(section(`${empty}<s:extLst mod="1"/>`)),
        list(section(`${empty}<s:extLst/><s:extLst/>`)),
        list(section(`<s:sldIdLst>${slide.repeat(2)}</s:sldIdLst>`)),
        list(
            section(`<s:sldIdLst>${slide}</s:sldIdLst>`) +
                section(`<s:sldIdLst>${slide}</s:sldIdLst>`, second),
        ),
        ...[
            '<s:sldId/>',
            '<s:sldId id="255"/>',
            '<s:sldId id="2147483648"/>',
            '<s:sldId id="256"><s:other/></s:sldId>',
            '<s:other/>',
        ].map((child) => list(section(`<s:sldIdLst>${child}</s:sldIdLst>`))),
    ])('拒绝结构或标识错误的节 %#', (body) => {
        expect(() => parse(body)).toThrow(
            expect.objectContaining({ code: 'INVALID_PRESENTATION' }),
        );
    });
});
