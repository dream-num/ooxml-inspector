import { readXml } from '@ooxml-inspector/xml';
import { expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS } from '../src/common/namespace.js';
import { readDrawingScale2D } from '../src/main/geometry.js';

const sx = '<a:sx n="-9223372036854775808" d="9223372036854775807"/>';
const sy = '<a:sy n="+001" d="-0"/>';
function parse(body: string) {
    return readXml(`<scale xmlns:a="${DRAWINGML_MAIN_NS}">${body}</scale>`, (r) => {
        r.readRoot();
        return readDrawingScale2D(r, DRAWINGML_MAIN_NS, 'INVALID_DRAWING', '/test.xml');
    });
}
it('缩放比保留完整 64 位整数，不约分或求值', () => {
    expect(parse(sx + sy)).toStrictEqual({
        sx: { n: '-9223372036854775808', d: '9223372036854775807' },
        sy: { n: '1', d: '0' },
    });
});
it.each([
    '',
    sx,
    sy,
    sy + sx,
    sx + sy + sx,
    sx + sx + sy,
    sx.replace('5808', '5809') + sy,
    sx.replace('5807', '5808') + sy,
    sx + sy.replace('+001', '1.0'),
    sx + sy.replace('d="-0"', ''),
    sx + sy.replace('/>', '><a:bad/></a:sy>'),
])('拒绝非法比例声明 %#', (body) => {
    expect(() => parse(body)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path: '/test.xml' }),
    );
});
