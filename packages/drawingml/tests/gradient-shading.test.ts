import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS, readDrawingFill } from '../src/index.js';

function gradient(content: string, ns = DRAWINGML_MAIN_NS) {
    const fill = readXml(
        `<a:gradFill xmlns:a="${ns}" xmlns:x="urn:other">${content}</a:gradFill>`,
        (r) => readDrawingFill(r, r.readRoot(), ns, 'INVALID_CHART', '/chart.xml'),
    );
    if (fill.type !== 'gradFill') throw new Error('missing gradient');
    return fill;
}

const stops = `<a:gsLst>
    <a:gs pos="0%"><a:schemeClr val="phClr"/></a:gs>
    <a:gs pos="100%"><a:srgbClr val="112233"/></a:gs>
</a:gsLst>`;

describe('DrawingML 渐变方向与区域', () => {
    it('区分省略、空元素和显式零值', () => {
        const empty = gradient('<x:lin/><x:tileRect/>');
        expect(empty.shade).toBeUndefined();
        expect(empty.tileRect).toBeUndefined();
        expect(gradient('<a:lin/>').shade).toStrictEqual({
            type: 'lin',
            ang: undefined,
            scaled: undefined,
        });
        expect(gradient('<a:lin ang="0" scaled="0"/>').shade).toEqual({
            type: 'lin',
            ang: 0,
            scaled: false,
        });
        const path = gradient('<a:path/><a:tileRect/>');
        expect(path.shade).toStrictEqual({ type: 'path', path: undefined, fillToRect: undefined });
        expect(path.tileRect).toStrictEqual({
            l: undefined,
            t: undefined,
            r: undefined,
            b: undefined,
        });
    });

    it('保留角度上界以内的整数与显式缩放', () => {
        const fill = gradient(
            `${stops}<a:lin ang="21599999" scaled="true"/><a:tileRect l="0" t="-25000"/>`,
        );
        expect(fill.stops.map(({ pos }) => pos)).toEqual([0, 100000]);
        expect(fill.shade).toEqual({ type: 'lin', ang: 21599999, scaled: true });
        expect(fill.tileRect).toMatchObject({ l: 0, t: -25000 });
    });

    it.each(['shape', 'rect', 'circle'])('Strict 路径 %s 的两组相对矩形独立保留', (path) => {
        const fill = gradient(
            `${stops}<a:path path="${path}"><x:fillToRect/><a:fillToRect l="0%" t="12.5%"/></a:path>
            <a:tileRect r="-100%" b="125.25%"/>`,
            DRAWINGML_MAIN_STRICT_NS,
        );
        expect(fill.shade).toStrictEqual({
            type: 'path',
            path,
            fillToRect: { l: 0, t: 12500, r: undefined, b: undefined },
        });
        expect(fill.tileRect).toStrictEqual({ l: undefined, t: undefined, r: -100000, b: 125250 });
    });

    it.each([
        '<a:lin ang="-1"/>',
        '<a:lin ang="21600000"/>',
        '<a:lin ang="1.5"/>',
        '<a:lin scaled="yes"/>',
        '<a:path path="oval"/>',
        '<a:path><a:fillToRect/><a:fillToRect/></a:path>',
        '<a:path><a:tileRect/></a:path>',
        '<a:lin><a:fillToRect/></a:lin>',
        '<a:path><a:fillToRect><a:lin/></a:fillToRect></a:path>',
        '<a:tileRect><a:lin/></a:tileRect>',
        '<a:lin/><a:path/>',
        '<a:path/><a:lin/>',
        '<a:lin/><a:lin/>',
        '<a:path/><a:path/>',
        '<a:tileRect/><a:tileRect/>',
        '<a:tileRect/><a:path/>',
        `<a:lin/>${stops}`,
        `<a:tileRect/>${stops}`,
        '<a:fillToRect/>',
        '<a:tileRect r="x"/>',
        stops.replace('</a:gsLst>', '<a:lin/></a:gsLst>'),
    ])('拒绝非法渐变 %s', (content) => {
        expect(() => gradient(content)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });

    it.each(['<a:tileRect l="0"/>', '<a:path><a:fillToRect r="50000"/></a:path>'])(
        'Strict 拒绝不带百分号的矩形偏移 %s',
        (content) => {
            expect(() => gradient(content, DRAWINGML_MAIN_STRICT_NS)).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
            );
        },
    );
});
