import { openPackage } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, parseChartColorStylePart } from '../src/index.js';

const ns = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const color = '<a:schemeClr val="accent2"/>';
const wrap = (body: string, attrs = 'meth="cycle"') =>
    `<cs:colorStyle xmlns:cs="${ns}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:f="urn:test" ${attrs}>${body}</cs:colorStyle>`;
function parse(xml: string) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/></Types>',
            ),
            'palette.xml': strToU8(xml),
        }),
    ).part('/palette.xml');
    if (!part) throw new Error('缺少图表配色部件');
    return parseChartColorStylePart(part);
}

describe('图表配色', () => {
    it('按顺序保留重复颜色、颜色自身的变换、空变体和多次变换', () => {
        const p = parse(
            wrap(
                `${color}<a:srgbClr val="CC1122"><a:alpha val="50%"/></a:srgbClr>${color}
          <cs:variation/><cs:variation><a:lumMod val="80000"/><a:lumOff val="20000"/><a:inv/></cs:variation>
          <cs:extLst><a:ext uri="x"><f:entry/></a:ext></cs:extLst>`,
                'meth=" custom " id=" +00 "',
            ),
        );
        expect(p.path).toBe('/palette.xml');
        expect(p.rawPart.path).toBe(p.path);
        expect(p.xmlDocument()).toBe(p.xmlDocument());
        expect(p.meth).toBe(' custom ');
        expect(p.id).toBe(0);
        expect(p.colors).toEqual([
            { type: 'schemeClr', val: 'accent2', transforms: [] },
            { type: 'srgbClr', val: 'CC1122', transforms: [{ type: 'alpha', val: 50000 }] },
            { type: 'schemeClr', val: 'accent2', transforms: [] },
        ]);
        expect(p.variations).toEqual([
            { transforms: [] },
            {
                transforms: [
                    { type: 'lumMod', val: 80000 },
                    { type: 'lumOff', val: 20000 },
                    { type: 'inv' },
                ],
            },
        ]);
        expect(p.extLst).toMatchObject([{ type: 'unknown', uri: 'x', node: { name: 'ext' } }]);
    });

    it('保留空方法名、缺失编号与缺失变体，跳过外部命名空间同名元素', () => {
        const p = parse(wrap(`<f:schemeClr/>${color}<f:variation/>`, 'meth=""'));
        expect(p).toMatchObject({
            meth: '',
            id: undefined,
            colors: [{ val: 'accent2' }],
            variations: [],
            extLst: [],
        });
    });

    it.each([
        wrap(color).replace(ns, 'urn:other'),
        wrap(color).replaceAll('colorStyle', 'wrong'),
        wrap(color, ''),
        wrap(color, 'meth="cycle" id="4294967296"'),
        wrap(color, 'meth="cycle" id="-1"'),
        wrap(''),
        wrap('<f:schemeClr/>'),
        wrap('<cs:variation/>'),
        wrap('<a:schemeClr/>'),
        wrap(`<cs:variation/>${color}`),
        wrap(`${color}<cs:variation/>${color}`),
        wrap(`${color}<cs:variation><a:lumMod/></cs:variation>`),
        wrap(`${color}<cs:variation><a:unknown/></cs:variation>`),
        wrap(`${color}<cs:variation><cs:variation/></cs:variation>`),
        wrap(`${color}<cs:extLst/><cs:variation/>`),
        wrap(`${color}<cs:extLst/><cs:extLst/>`),
        wrap(`${color}<cs:extLst><a:ext/></cs:extLst>`),
        wrap(`${color}<cs:extLst><cs:ext uri="x"/></cs:extLst>`),
        wrap(`${color}<cs:other/>`),
    ])('拒绝不合法的局部声明 %#', (xml) => {
        expect(() => parse(xml)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/palette.xml' }),
        );
    });

    it('透传 XML 语法错误', () => {
        expect(() => parse(wrap(color).replace('</cs:colorStyle>', ''))).toThrow(XmlError);
    });
});
