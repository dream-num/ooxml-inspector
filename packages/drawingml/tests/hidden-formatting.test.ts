import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { readDrawingShapeProperties } from '../src/main/shape-props.js';

const fillUri = '{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}';
const lineUri = '{91240B29-F687-4F45-9708-019B960494DF}';
const fill = '<x:hiddenFill><d:grpFill/></x:hiddenFill>';
const line = '<x:hiddenLine/>';

function parse(items: string, ns = DRAWINGML_MAIN_NS) {
    return readXml(
        `<a:spPr xmlns:a="${ns}" xmlns:d="${DRAWINGML_MAIN_NS}" xmlns:x="http://schemas.microsoft.com/office/drawing/2010/main">
<a:solidFill/><a:extLst>${items}</a:extLst></a:spPr>`,
        (r) => readDrawingShapeProperties(r, r.readRoot(), ns, 'INVALID_DRAWING', '/drawing.xml'),
    );
}
describe('形状隐藏格式', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '保留可见填充、未知扩展和空隐藏线条 %s',
        (ns) => {
            const shape = parse(
                `<a:ext uri="other">${fill}</a:ext><a:ext uri="${fillUri.toLowerCase()}">${fill}</a:ext><a:ext uri="${lineUri}">${line}</a:ext>`,
                ns,
            );
            expect(shape.fill?.type).toBe('solidFill');
            expect(shape.ln).toBeUndefined();
            expect(shape.extLst).toMatchObject([
                { type: 'unknown', uri: 'other' },
                { type: 'hiddenFill', uri: fillUri.toLowerCase(), fill: { type: 'grpFill' } },
                { type: 'hiddenLine', ln: { w: undefined, fill: undefined } },
            ]);
            const first = shape.extLst[0];
            if (first?.type !== 'unknown') expect.fail('缺少未知扩展');
            expect(first.node.children()[0]?.name).toBe('hiddenFill');
        },
    );
    it('Strict 宿主中的隐藏线条使用扩展指定的命名空间，保留嵌套扩展', () => {
        const shape = parse(
            `<a:ext uri="${lineUri}"><x:hiddenLine><d:noFill/><d:extLst><d:ext uri="urn:test"><x:data/></d:ext></d:extLst></x:hiddenLine></a:ext>`,
            DRAWINGML_MAIN_STRICT_NS,
        );
        const ext = shape.extLst[0];
        if (ext?.type !== 'hiddenLine') expect.fail('缺少隐藏线条');
        expect(ext.ln.fill?.type).toBe('noFill');
        expect(ext.ln.extLst[0]?.node.children()[0]?.name).toBe('data');
    });
    it.each([
        `<a:ext uri="${lineUri}"><x:hiddenLine><a:grpFill/></x:hiddenLine></a:ext>`,
        `<a:ext uri="${lineUri}"><x:hiddenLine><a:extLst><a:ext/></a:extLst></x:hiddenLine></a:ext>`,
        `<a:ext uri="${lineUri}"><x:hiddenLine><a:ln/></x:hiddenLine></a:ext>`,
        '<a:ext/>',
        `<a:ext uri="${lineUri}"><x:hiddenLine w="-1"/></a:ext>`,
        `<a:ext uri="${lineUri}">${fill}</a:ext>`,
        ...[
            '',
            line,
            fill + fill,
            '<x:hiddenFill/>',
            '<a:hiddenFill><a:noFill/></a:hiddenFill>',
            '<x:hiddenFill><a:noFill/><a:grpFill/></x:hiddenFill>',
            '<x:hiddenFill><a:ln/></x:hiddenFill>',
        ].map((body) => `<a:ext uri="${fillUri}">${body}</a:ext>`),
    ])('已知结构错误沿用宿主错误码和路径 %s', (items) => {
        expect(() => parse(items)).toThrow(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});
