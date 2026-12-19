import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { XmlError } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { parseSlideLayoutPart } from '../../../src/parts/slide-layout/index.js';
import {
    canvas,
    ext,
    invalidSequences,
    mce,
    part,
    slots,
    snapshot,
    xml,
} from '../layout-master.js';

const mapping = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
function parse(body = canvas, attrs = '', strict = false) {
    return parseSlideLayoutPart(part(xml('sldLayout', body, attrs, strict)));
}
const invalid = expect.objectContaining({
    name: 'PptxError',
    code: 'INVALID_SLIDE_LAYOUT',
    path: '/test.xml',
});
describe('幻灯片版式', () => {
    it('保留省略态并按需缓存 XML 快照', () => {
        expect(snapshot(() => parse(), 'sldLayout')).toMatchObject({
            cSld: { spTree: { children: [] } },
            clrMapOvr: undefined,
            hf: undefined,
            showMasterSp: undefined,
            showMasterPhAnim: undefined,
            matchingName: undefined,
            type: undefined,
            preserve: undefined,
            userDrawn: undefined,
            extLst: [],
            extLstMod: undefined,
        });
    });
    it.each(
        'title tx twoColTx tbl txAndChart chartAndTx dgm chart txAndClipArt clipArtAndTx titleOnly blank txAndObj objAndTx objOnly obj txAndMedia mediaAndTx objOverTx txOverObj txAndTwoObj twoObjAndTx twoObjOverTx fourObj vertTx clipArtAndVertTx vertTitleAndTx vertTitleAndTxOverChart twoObj objAndTwoObj twoObjAndObj cust secHead twoTxTwoObj objTx picTx'.split(
            ' ',
        ),
    )('读取版式类型 %s', (type) => {
        expect(parse(canvas, `type=" ${type}&#x9;"`).type).toBe(type);
    });
    it.each([true, false])('保留匹配名、颜色映射、页眉页脚与扩展，Strict=%s', (strict) => {
        const model = parse(
            `<a:hf/>${canvas}${mapping}${mce}<p:timing/><p:hf sldNum="false" hdr="1" ftr="0" dt="true"><a:hf/>${ext}</p:hf>${ext}`,
            'matchingName=" 名 " preserve="0" userDrawn="1" showMasterSp="false" showMasterPhAnim="true"',
            strict,
        );
        expect(model).toMatchObject({
            matchingName: ' 名 ',
            preserve: false,
            userDrawn: true,
            showMasterSp: false,
            showMasterPhAnim: true,
            clrMapOvr: { type: 'master' },
            hf: {
                sldNum: false,
                hdr: true,
                ftr: false,
                dt: true,
                extLstMod: true,
                extLst: [{ uri: 'test' }],
            },
            extLstMod: true,
            extLst: [{ uri: 'test' }],
        });
        expect(model.transition).toMatchObject({
            type: 'alternateContent',
            choices: [{ requires: 'a', transition: { type: 'transition', effect: undefined } }],
            fallback: undefined,
        });
        expect(model.xmlDocument().findFirst('transition')).toBeDefined();
        const other = parse(
            `${canvas}<p:clrMapOvr><a:overrideClrMapping ${slots}/></p:clrMapOvr><p:hf/>`,
            'matchingName=""',
            strict,
        );
        expect(other).toMatchObject({
            matchingName: '',
            clrMapOvr: { type: 'override', mapping: { bg1: 'lt1' } },
            hf: {
                sldNum: undefined,
                hdr: undefined,
                ftr: undefined,
                dt: undefined,
                extLst: [],
                extLstMod: undefined,
            },
        });
    });
    it.each(['<sldLayout/>', xml('sld', canvas), '<bad/>'])('拒绝非法根节点 #%#', (source) =>
        expect(() => parseSlideLayoutPart(part(source))).toThrow(invalid),
    );
    it('原样透出底层 XML 语法错误', () => {
        expect(() => parseSlideLayoutPart(part('<bad'))).toThrow(XmlError);
    });
    it.each([
        'type="bad"',
        'type=""',
        'type="&#xA0;tx"',
        ...['showMasterSp', 'showMasterPhAnim', 'preserve', 'userDrawn'].map((k) => `${k}="yes"`),
    ])('拒绝非法属性 %s', (attrs) => expect(() => parse(canvas, attrs)).toThrow(invalid));
    it.each([
        '',
        '<p:cSld/>',
        ...invalidSequences([canvas, mapping, '<p:transition/>', '<p:timing/>', '<p:hf/>', ext]),
        ...[
            '<p:other/>',
            '<p:clrMapOvr/>',
            '<p:extLst mod="yes"/>',
            '<p:extLst><p:ext/></p:extLst>',
            '<p:hf><p:bad/></p:hf>',
            `<p:hf>${ext}${ext}</p:hf>`,
            '<p:hf><p:extLst mod="2"/></p:hf>',
            ...['sldNum', 'hdr', 'ftr', 'dt'].map((k) => `<p:hf ${k}="yes"/>`),
        ].map((s) => canvas + s),
    ])('拒绝非法结构 #%#', (body) => expect(() => parse(body)).toThrow(invalid));
    it('保留画布 DrawingML 错误', () =>
        expect(() => parse(canvas.replace('id="1"', 'id="-1"'))).toThrow(
            expect.objectContaining({
                code: 'INVALID_SLIDE_LAYOUT',
                cause: expect.any(DrawingMlError),
            }),
        ));
});
