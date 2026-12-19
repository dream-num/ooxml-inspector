import { readXml } from '@ooxml-inspector/xml';
import { expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { DrawingMlError } from '../src/errors.js';
import { readDrawingAnimationTarget } from '../src/main/animation-target.js';
import {
    parseDrawingPercentage,
    parseFixedPercentage,
    parsePositivePercentage,
} from '../src/main/geometry.js';

const path = '/slide.xml';
function parse(body: string, ns: string = DRAWINGML_MAIN_NS) {
    return readXml(`<target xmlns:a="${ns}">${body}</target>`, (r) => {
        r.readRoot();
        return readDrawingAnimationTarget(r, ns, 'INVALID_DRAWING', path);
    });
}
it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])('图形目标保留省略值与负索引 %s', (ns) => {
    expect(parse('<a:dgm/>', ns)).toStrictEqual({ type: 'dgm', bldStep: undefined, id: undefined });
    expect(parse('<a:chart bldStep="ptInSeries" seriesIdx="-1"/>', ns)).toStrictEqual({
        type: 'chart',
        seriesIdx: -1,
        categoryIdx: undefined,
        bldStep: 'ptInSeries',
    });
    expect(parseDrawingPercentage('-125%', ns, 'spd', 'INVALID_DRAWING', path)).toBe(-125000);
    expect(parsePositivePercentage('120%', ns, 'tmPct', 'INVALID_DRAWING', path)).toBe(120000);
    expect(() => parsePositivePercentage('-1%', ns, 'tmPct', 'INVALID_DRAWING', path)).toThrow(
        DrawingMlError,
    );
});
it.each([
    '',
    '<a:dgm id="abc"/>',
    '<a:dgm bldStep="series"/>',
    '<a:chart/>',
    '<a:chart bldStep="bg"/>',
    '<a:chart bldStep="series" seriesIdx="2147483648"/>',
    '<a:dgm/><a:dgm/>',
    '<a:dgm><a:sp/></a:dgm>',
])('拒绝无效图形目标 %s', (body) => {
    expect(() => parse(body)).toThrow(DrawingMlError);
});

it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
    '颜色动画的固定百分比允许正负边界 %s',
    (ns) => {
        expect(parseFixedPercentage('-100%', ns, 'r', 'INVALID_DRAWING', path)).toBe(-100000);
        expect(parseFixedPercentage('100%', ns, 'r', 'INVALID_DRAWING', path)).toBe(100000);
        expect(() => parseFixedPercentage('-100.1%', ns, 'r', 'INVALID_DRAWING', path)).toThrow(
            DrawingMlError,
        );
    },
);
