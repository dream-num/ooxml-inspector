import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { XmlError } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { OFFICE_REL_NS } from '../../../src/common/namespace.js';
import { parseSlideMasterPart } from '../../../src/parts/slide-master/index.js';
import {
    canvas,
    ext,
    invalidSequences,
    mce,
    part,
    requiredMaster,
    slots,
    snapshot,
    xml,
} from '../layout-master.js';

function parse(body = requiredMaster, attrs = '', strict = false) {
    return parseSlideMasterPart(part(xml('sldMaster', body, attrs, strict)));
}
function list(entries: string) {
    return `<p:sldLayoutIdLst>${entries}</p:sldLayoutIdLst>`;
}
const invalid = expect.objectContaining({
    name: 'PptxError',
    code: 'INVALID_SLIDE_MASTER',
    path: '/test.xml',
});
describe('幻灯片母版', () => {
    it('保留省略态并按需缓存 XML 快照', () => {
        expect(snapshot(() => parse(), 'sldMaster')).toMatchObject({
            cSld: { spTree: { children: [] } },
            clrMap: { bg1: 'lt1', tx2: 'dk2' },
            sldLayoutIds: [],
            hf: undefined,
            txStyles: undefined,
            preserve: undefined,
            extLst: [],
            extLstMod: undefined,
        });
        expect(parse(requiredMaster + list('')).sldLayoutIds).toEqual([]);
    });
    it('保留空的母版文本样式', () => {
        expect(parse(`${requiredMaster}<p:txStyles/>`).txStyles).toStrictEqual({
            titleStyle: undefined,
            bodyStyle: undefined,
            otherStyle: undefined,
            extLst: [],
        });
    });
    it.each([true, false])('按宿主命名空间读取三类文本样式与扩展，Strict=%s', (strict) => {
        const model = parse(
            `${requiredMaster}<p:txStyles>
            <a:titleStyle/>
            <p:titleStyle><a:lvl1pPr><a:defRPr sz="4400"/></a:lvl1pPr></p:titleStyle>
            <p:bodyStyle><a:lvl2pPr><a:buChar char="•"/></a:lvl2pPr></p:bodyStyle>
            <p:otherStyle><a:defPPr algn="r"/></p:otherStyle>
            <p:extLst><p:ext uri="styles"><a:x/></p:ext></p:extLst>
        </p:txStyles>`,
            '',
            strict,
        );
        expect(model.txStyles).toMatchObject({
            titleStyle: { lvl1pPr: { defRPr: { sz: 4400 } } },
            bodyStyle: { lvl2pPr: { bullet: { type: 'buChar', char: '•' } } },
            otherStyle: { defPPr: { algn: 'r' } },
            extLst: [{ uri: 'styles', node: { name: 'ext' } }],
        });
    });
    it.each([
        ...invalidSequences([
            '<p:titleStyle/>',
            '<p:bodyStyle/>',
            '<p:otherStyle/>',
            '<p:extLst/>',
        ]),
        '<p:extLst mod="1"/>',
        '<p:bad/>',
    ])('拒绝非法母版文本样式结构 #%#', (children) => {
        expect(() => parse(`${requiredMaster}<p:txStyles>${children}</p:txStyles>`)).toThrow(
            invalid,
        );
    });
    it('标题样式保留 DrawingML 错误原因并透出 XML 语法错误', () => {
        const read = (content: string) =>
            parse(
                `${requiredMaster}<p:txStyles><p:titleStyle>${content}</p:titleStyle></p:txStyles>`,
            );
        expect(() => read('<a:lvl1pPr/><a:defPPr/>')).toThrow(
            expect.objectContaining({
                name: 'PptxError',
                code: 'INVALID_SLIDE_MASTER',
                path: '/test.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
        expect(() => read('<a:defPPr>')).toThrow(XmlError);
    });
    it.each([true, false])('读取版式列表、页眉页脚与扩展，Strict=%s', (strict) => {
        const ids = list(
            '<a:other/><p:sldLayoutId r:id=" a&#x9;" id="2147483648"><a:v/><p:extLst><p:ext uri="x"/></p:extLst></p:sldLayoutId><p:sldLayoutId r:id="b"/><p:sldLayoutId r:id="c"/><p:sldLayoutId r:id="d" id="4294967295"/>',
        );
        const model = parse(
            `<a:other/>${requiredMaster}${ids}${mce}<p:timing/><p:hf hdr="0">${ext}</p:hf><p:txStyles><p:titleStyle/></p:txStyles>${ext}`,
            'preserve="1"',
            strict,
        );
        expect(model).toMatchObject({
            preserve: true,
            sldLayoutIds: [
                { id: 2147483648, rId: 'a', extLst: [{ uri: 'x' }] },
                { id: undefined, rId: 'b', extLst: [] },
                { id: undefined, rId: 'c', extLst: [] },
                { id: 4294967295, rId: 'd' },
            ],
            hf: { hdr: false, extLstMod: true },
            extLstMod: true,
            extLst: [{ uri: 'test' }],
        });
        expect(model.xmlDocument().findFirst('titleStyle')).toBeDefined();
        expect(model.transition).toMatchObject({
            type: 'alternateContent',
            choices: [{ requires: 'a', transition: { type: 'transition', effect: undefined } }],
            fallback: undefined,
        });
        expect(model.xmlDocument().findFirst('transition')).toBeDefined();
    });
    it.each(['<sldMaster/>', xml('sld', canvas), '<bad/>'])('拒绝非法根节点 #%#', (source) =>
        expect(() => parseSlideMasterPart(part(source))).toThrow(invalid),
    );
    it('原样透出底层 XML 语法错误', () => {
        expect(() => parseSlideMasterPart(part('<bad'))).toThrow(XmlError);
    });
    it('跳过必填项时立即报错', () => {
        expect(() => parse('<p:clrMap/>')).toThrow(/Missing required <cSld>/);
        expect(() => parse(canvas + list('<p:bad/>'))).toThrow(/Missing required <clrMap>/);
        expect(() => parse(requiredMaster, 'preserve="yes"')).toThrow(invalid);
    });
    it.each([
        '',
        canvas,
        '<p:cSld/>',
        `${canvas}<p:clrMap/>`,
        requiredMaster.replace('lt1', 'bad'),
        ...invalidSequences([
            canvas,
            `<p:clrMap ${slots}/>`,
            list(''),
            '<p:transition/>',
            '<p:timing/>',
            '<p:hf/>',
            '<p:txStyles/>',
            ext,
        ]),
        ...[
            '<p:other/>',
            '<p:extLst mod="yes"/>',
            '<p:extLst><p:ext/></p:extLst>',
            '<p:hf dt="2"/>',
            '<p:hf><p:bad/></p:hf>',
            `<p:hf>${ext}${ext}</p:hf>`,
        ].map((s) => requiredMaster + s),
    ])('拒绝非法结构 #%#', (body) => expect(() => parse(body)).toThrow(invalid));
    it.each([
        '<p:bad/>',
        '<p:sldLayoutId/>',
        '<p:sldLayoutId r:id=" "/>',
        `<p:sldLayoutId xmlns:r="${OFFICE_REL_NS}" r:id="x"/>`,
        '<p:sldLayoutId id="2147483648" r:id="a"/><p:sldLayoutId id="+2147483648" r:id="b"/>',
        ...['2147483647', '4294967296', '-1', '1e10', ''].map(
            (id) => `<p:sldLayoutId id="${id}" r:id="x"/>`,
        ),
        ...[
            '<p:bad/>',
            '<p:extLst/><p:extLst/>',
            '<p:extLst mod="1"/>',
            '<p:extLst><p:ext/></p:extLst>',
        ].map((s) => `<p:sldLayoutId r:id="x">${s}</p:sldLayoutId>`),
    ])('拒绝非法版式引用 #%#', (entries) =>
        expect(() => parse(requiredMaster + list(entries), '', true)).toThrow(invalid),
    );
    it('保留画布 DrawingML 错误', () =>
        expect(() => parse(requiredMaster.replace('id="1"', 'id="-1"'))).toThrow(
            expect.objectContaining({
                code: 'INVALID_SLIDE_MASTER',
                cause: expect.any(DrawingMlError),
            }),
        ));
});
