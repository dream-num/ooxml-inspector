import { readXml } from '@ooxml-inspector/xml';
import { expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { DrawingMlError } from '../src/errors.js';
import { readDrawingAnimationBuild } from '../src/main/animation-build.js';

function parse(body: string, ns: string) {
    return readXml(`<build xmlns:a="${ns}">${body}</build>`, (r) => {
        r.readRoot();
        return readDrawingAnimationBuild(r, ns, 'INVALID_DRAWING', '/test.xml');
    });
}

it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])('保留图形构建的省略与显式值 %s', (ns) => {
    expect(parse('<a:bldDgm/>', ns)).toStrictEqual({
        type: 'bldDgm',
        bld: undefined,
        rev: undefined,
    });
    expect(parse('<a:bldChart animBg="false" bld=" series "/>', ns)).toStrictEqual({
        type: 'bldChart',
        bld: 'series',
        animBg: false,
    });
    expect(() => parse('<a:bldChart/><a:bldDgm/>', ns)).toThrow(DrawingMlError);
});
