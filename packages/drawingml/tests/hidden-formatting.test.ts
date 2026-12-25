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

describe('形状隐藏效果', () => {
    const uri = '{AF507438-7753-43E0-B8FC-AC1667EBCBE1}';
    const effects = (xml: string, id = uri) =>
        `<a:ext uri="${id}"><x:hiddenEffects>${xml}</x:hiddenEffects></a:ext>`;
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '按扩展命名空间区分空列表、效果图与未知 URI %s',
        (ns) => {
            const shape = parse(
                effects('<d:effectLst/>', uri.toLowerCase()) +
                    effects('<d:effectDag/>') +
                    effects('<d:effectLst/>', 'other'),
                ns,
            );
            expect(shape.effectLst).toBeUndefined();
            expect(shape.extLst).toMatchObject([
                {
                    type: 'hiddenEffects',
                    uri: uri.toLowerCase(),
                    effectLst: { outerShdw: undefined },
                },
                { type: 'hiddenEffects', uri, effectLst: undefined },
                { type: 'unknown', uri: 'other', node: { name: 'ext' } },
            ]);
        },
    );
    it('Strict 形状按载荷命名空间读取隐藏阴影和效果图', () => {
        const shape = parse(
            effects(
                '<a:effectLst><a:outerShdw dist="35921"><a:srgbClr val="808080"/></a:outerShdw></a:effectLst>',
            ) + effects('<a:effectDag/>'),
            DRAWINGML_MAIN_STRICT_NS,
        );
        expect(shape.extLst).toMatchObject([
            {
                type: 'hiddenEffects',
                effectLst: { outerShdw: { dist: 35921, color: { val: '808080' } } },
            },
            { type: 'hiddenEffects', effectLst: undefined },
        ]);
    });
    it('Strict 形状按 Transitional 载荷读取阴影缩放和颜色', () => {
        const shape = parse(
            effects(
                '<d:effectLst><d:outerShdw sx="50000"><d:srgbClr val="808080"/></d:outerShdw></d:effectLst>',
            ),
            DRAWINGML_MAIN_STRICT_NS,
        );
        expect(shape.extLst).toMatchObject([
            {
                type: 'hiddenEffects',
                effectLst: { outerShdw: { sx: 50000, color: { val: '808080' } } },
            },
        ]);
    });
    it('Transitional 宿主仍拒绝只有 Strict 分支的隐藏效果', () => {
        const xml = `<s:effectLst xmlns:s="${DRAWINGML_MAIN_STRICT_NS}"/>`;
        expect(() => parse(effects(xml))).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING' }),
        );
    });
    it.each([
        '',
        '<d:effectLst/><d:effectDag/>',
        '<d:effectLst/><d:effectLst/>',
        '<d:effectDag/><d:effectLst/>',
        '<d:glow/>',
        '<d:effectLst><d:outerShdw/></d:effectLst>',
        '<a:effectLst/><d:effectDag/>',
        '<d:effectLst/><a:effectLst/>',
        '<a:effectLst><a:outerShdw/></a:effectLst>',
        '<other:effectLst xmlns:other="urn:other"/>',
    ])('拒绝缺少有效分支或内容错误的隐藏效果 %s', (content) => {
        expect(() => parse(effects(content), DRAWINGML_MAIN_STRICT_NS)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});
