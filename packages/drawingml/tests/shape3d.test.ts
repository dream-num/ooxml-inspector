import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import {
    readDrawingGroupShapeProperties,
    readDrawingShapeProperties,
} from '../src/main/shape-props.js';

function properties(content: string, strict = false) {
    const ns = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
    return readXml(`<a:spPr xmlns:a="${ns}" xmlns:x="urn:other">${content}</a:spPr>`, (r) =>
        readDrawingShapeProperties(r, r.readRoot(), ns, 'INVALID_DRAWING', '/drawing.xml'),
    );
}

const top = '<a:bevelT/>';
const bottom = '<a:bevelB/>';
const extrusion = '<a:extrusionClr><a:srgbClr val="123456"/></a:extrusionClr>';
const contour =
    '<a:contourClr><a:schemeClr val="phClr"><a:alpha val="35%"/></a:schemeClr></a:contourClr>';
const ext = '<a:extLst><a:ext uri="urn:test"><x:data v="ok"/></a:ext></a:extLst>';
const shape = (inner: string) => `<a:sp3d>${inner}</a:sp3d>`;
const invalid = expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' });

describe('三维形状属性', () => {
    it('区分缺少形状属性、空形状属性、空斜面和显式默认值', () => {
        expect(properties('<x:sp3d/>').sp3d).toBeUndefined();
        expect(properties('<a:sp3d/>').sp3d).toStrictEqual({
            z: undefined,
            extrusionH: undefined,
            contourW: undefined,
            prstMaterial: undefined,
            bevelT: undefined,
            bevelB: undefined,
            extrusionClr: undefined,
            contourClr: undefined,
            extLst: [],
        });
        expect(properties(shape(top)).sp3d?.bevelT).toStrictEqual({
            w: undefined,
            h: undefined,
            prst: undefined,
        });
        expect(
            properties(`<a:sp3d z="0" extrusionH="0" contourW="0" prstMaterial="warmMatte">
   <a:bevelB w="76200" h="76200" prst="circle"/></a:sp3d>`).sp3d,
        ).toMatchObject({
            z: 0,
            extrusionH: 0,
            contourW: 0,
            prstMaterial: 'warmMatte',
            bevelB: { w: 76200, h: 76200, prst: 'circle' },
        });
    });
    it('Strict 无场景也保留带单位的深度、两种颜色与未知扩展', () => {
        const obj = properties(
            `<a:sp3d z="-3pt" extrusionH="27273042316900" contourW="1" prstMaterial=" softmetal ">
    <x:bevelT/><a:bevelB prst=" artDeco " h="0"/>${extrusion}${contour}${ext}</a:sp3d>`,
            true,
        );
        expect(obj.scene3d).toBeUndefined();
        expect(obj.sp3d).toMatchObject({
            z: '-3pt',
            extrusionH: 27273042316900,
            contourW: 1,
            prstMaterial: 'softmetal',
            bevelT: undefined,
            bevelB: { prst: 'artDeco', h: 0, w: undefined },
            extrusionClr: { type: 'srgbClr', val: '123456', transforms: [] },
            contourClr: {
                type: 'schemeClr',
                val: 'phClr',
                transforms: [{ type: 'alpha', val: 35000 }],
            },
            extLst: [{ type: 'unknown', uri: 'urn:test' }],
        });
        expect(obj.sp3d?.extLst[0]?.node.child('data', 'urn:other')?.attr('v')).toBe('ok');
    });
    it('颜色变换遵循所在 Part 的百分比词法', () => {
        const xml = shape(contour.replace('35%', '35000'));
        expect(properties(xml).sp3d?.contourClr?.transforms).toEqual([
            { type: 'alpha', val: 35000 },
        ]);
        expect(() => properties(xml, true)).toThrowError(invalid);
    });
    it('组合形状属性不能声明 sp3d', () => {
        const ns = DRAWINGML_MAIN_NS;
        expect(() =>
            readXml(`<a:grpSpPr xmlns:a="${ns}"><a:sp3d/></a:grpSpPr>`, (r) =>
                readDrawingGroupShapeProperties(
                    r,
                    r.readRoot(),
                    ns,
                    'INVALID_DRAWING',
                    '/drawing.xml',
                ),
            ),
        ).toThrowError(invalid);
    });
    it.each([
        '<a:sp3d/><a:sp3d/>',
        '<a:sp3d/><a:effectLst/>',
        ...[
            'z="-27273042329601"',
            'z="2px"',
            'extrusionH="-1"',
            'contourW="1pt"',
            'contourW="27273042316901"',
            'prstMaterial="softMetal"',
        ].map((a) => `<a:sp3d ${a}/>`),
        ...[
            top + top,
            bottom + top,
            bottom + bottom,
            extrusion + bottom,
            extrusion + extrusion,
            contour + extrusion,
            contour + contour,
            ext + contour,
            ext + ext,
            '<a:bevelT w="-1"/>',
            '<a:bevelB h="0.5"/>',
            '<a:bevelT prst="round"/>',
            '<a:bevelB><a:bevelT/></a:bevelB>',
            '<a:extrusionClr/>',
            '<a:contourClr><x:schemeClr val="phClr"/></a:contourClr>',
            '<a:extrusionClr><a:schemeClr val="phClr"/><a:schemeClr val="phClr"/></a:extrusionClr>',
            '<a:extLst><a:ext/></a:extLst>',
            '<a:unsupported/>',
        ].map(shape),
    ])('拒绝非法属性、颜色和顺序 %#', (xml) => {
        expect(() => properties(xml)).toThrowError(invalid);
    });
});
