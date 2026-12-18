import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS as main,
    readDrawingBlipFill,
    DRAWINGML_MAIN_STRICT_NS as strict,
} from '../src/index.js';

function parse(body: string, ns: string = main) {
    return readXml(
        `<a:blipFill xmlns:a="${ns}" xmlns:x="urn:other"><a:blip>${body}</a:blip></a:blipFill>`,
        (r) =>
            readDrawingBlipFill(r, r.readRoot(), ns, 'INVALID_CHART', '/chart.xml').blip?.effects,
    );
}

describe('a:blip 图片效果', () => {
    it('按顺序保留重复项，区分省略和显式零值，按命名空间识别效果', () => {
        expect(parse('')).toEqual([]);
        expect(
            parse(`<x:lum/><a:lum/><a:grayscl/><a:lum bright="0" contrast="-100000"/>
            <a:biLevel thresh="0"/><a:extLst/>`),
        ).toStrictEqual([
            { type: 'lum', bright: undefined, contrast: undefined },
            { type: 'grayscl' },
            { type: 'lum', bright: 0, contrast: -100000 },
            { type: 'biLevel', thresh: 0 },
        ]);
    });

    it('保留 Strict 的百分比、角度和 EMU，允许不透明度乘数超过 100%', () => {
        expect(
            parse(
                `<a:lum bright="100%" contrast="-0.01%"/><a:biLevel thresh="50%"/>
            <a:hsl hue="21599999" sat="-100%" lum="12.34%"/><a:tint hue="0" amt="-30%"/>
            <a:blur rad="27273042316900" grow="false"/>
            <a:alphaModFix amt="125.1234%"/><a:alphaRepl a="100%"/>
            <a:alphaBiLevel thresh="0%"/><a:alphaCeiling/><a:alphaFloor/>`,
                strict,
            ),
        ).toEqual([
            { type: 'lum', bright: 100000, contrast: -10 },
            { type: 'biLevel', thresh: 50000 },
            { type: 'hsl', hue: 21599999, sat: -100000, lum: 12340 },
            { type: 'tint', hue: 0, amt: -30000 },
            { type: 'blur', rad: 27273042316900, grow: false },
            { type: 'alphaModFix', amt: 125123.4 },
            { type: 'alphaRepl', a: 100000 },
            { type: 'alphaBiLevel', thresh: 0 },
            { type: 'alphaCeiling' },
            { type: 'alphaFloor' },
        ]);
    });

    it('保留可选参数省略，alphaMod 区分空容器和容器属性', () => {
        expect(
            parse(`<a:blur/><a:hsl/><a:tint/><a:alphaModFix/><a:alphaInv/>
            <a:alphaMod><a:cont/></a:alphaMod>
            <a:alphaMod><a:cont type="tree" name="top"><a:blur/></a:cont></a:alphaMod>`),
        ).toStrictEqual([
            { type: 'blur', rad: undefined, grow: undefined },
            { type: 'hsl', hue: undefined, sat: undefined, lum: undefined },
            { type: 'tint', hue: undefined, amt: undefined },
            { type: 'alphaModFix', amt: undefined },
            { type: 'alphaInv', color: undefined },
            { type: 'alphaMod', cont: { type: undefined, name: undefined } },
            { type: 'alphaMod', cont: { type: 'tree', name: 'top' } },
        ]);
    });

    it('按颜色选择读取替换色、双色和叠加填充', () => {
        const fg = '<a:schemeClr val="accent1"/>';
        const bg = '<a:srgbClr val="FF0080"><a:alpha val="0"/></a:srgbClr>';
        const left = { type: 'schemeClr', val: 'accent1', transforms: [] };
        const right = { type: 'srgbClr', val: 'FF0080', transforms: [{ type: 'alpha', val: 0 }] };
        expect(
            parse(`<a:alphaInv>${fg}</a:alphaInv><a:clrRepl>${bg}</a:clrRepl>
            <a:clrChange useA="0"><a:clrFrom>${fg}</a:clrFrom><a:clrTo>${bg}</a:clrTo></a:clrChange>
            <a:duotone>${bg}${fg}</a:duotone>
            <a:fillOverlay blend="mult"><a:solidFill>${fg}</a:solidFill></a:fillOverlay>`),
        ).toEqual([
            { type: 'alphaInv', color: left },
            { type: 'clrRepl', color: right },
            { type: 'clrChange', useA: false, clrFrom: left, clrTo: right },
            { type: 'duotone', colors: [right, left] },
            { type: 'fillOverlay', blend: 'mult', fill: { type: 'solidFill', color: left } },
        ]);
    });

    it('嵌套图片填充的效果归属各自图片', () => {
        const list = parse(
            `<a:fillOverlay blend="over"><a:blipFill><a:blip><a:grayscl/></a:blip></a:blipFill></a:fillOverlay><a:lum/>`,
        );
        expect(list).toMatchObject([
            {
                type: 'fillOverlay',
                fill: { type: 'blipFill', blipFill: { blip: { effects: [{ type: 'grayscl' }] } } },
            },
            { type: 'lum' },
        ]);
    });

    it.each(['<a:biLevel thresh="0"/>', '<a:lum bright="1"/>', '<a:alphaModFix amt="50000"/>'])(
        'Strict 拒绝裸整数 %s',
        (body) => {
            expect(() => parse(body, strict)).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART' }),
            );
        },
    );
    it.each([
        '<a:lum bright="-100001"/>',
        '<a:hsl hue="21600000"/>',
        '<a:tint amt="100.01%"/>',
        '<a:blur rad="-1"/>',
        '<a:blur grow="yes"/>',
        '<a:alphaBiLevel/>',
        '<a:biLevel thresh="-1"/>',
        '<a:biLevel thresh="100001"/>',
        '<a:alphaModFix amt="-1"/>',
        '<a:alphaRepl/>',
        '<a:grayscl><a:lum/></a:grayscl>',
        '<a:clrRepl/>',
        '<a:alphaInv><a:prstClr val="red"/><a:prstClr val="blue"/></a:alphaInv>',
        '<a:alphaMod/>',
        '<a:alphaMod><a:cont type="invalid"/></a:alphaMod>',
        '<a:alphaMod><a:cont/><a:cont/></a:alphaMod>',
        '<a:duotone><a:schemeClr val="dk1"/></a:duotone>',
        '<a:duotone><a:schemeClr val="dk1"/><a:schemeClr val="dk1"/><a:schemeClr val="dk1"/></a:duotone>',
        '<a:clrChange><a:clrTo><a:schemeClr val="dk1"/></a:clrTo><a:clrFrom><a:schemeClr val="dk2"/></a:clrFrom></a:clrChange>',
        '<a:clrChange><a:clrFrom><a:schemeClr val="dk1"/></a:clrFrom></a:clrChange>',
        '<a:fillOverlay><a:noFill/></a:fillOverlay>',
        '<a:fillOverlay blend="invalid"><a:noFill/></a:fillOverlay>',
        '<a:fillOverlay blend="screen"/>',
        '<a:fillOverlay blend="over"><a:noFill/><a:noFill/></a:fillOverlay>',
        '<a:fillOverlay blend="over"><a:blur/></a:fillOverlay>',
    ])('拒绝非法效果声明 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_CHART',
                path: '/chart.xml',
            }),
        );
    });
});
