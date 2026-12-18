import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    readDrawingLineProperties,
} from '../src/index.js';

function line(xml: string, ns = DRAWINGML_MAIN_NS) {
    return readXml(`<a:ln xmlns:a="${ns}" xmlns:x="urn:other">${xml}</a:ln>`, (r) =>
        readDrawingLineProperties(r, r.readRoot(), ns, 'INVALID_CHART', '/chart.xml'),
    );
}

describe('线条虚线与连接方式', () => {
    it('区分省略、空预设与空自定义列表', () => {
        expect(line('<x:prstDash/>').dash).toBeUndefined();
        expect(line('<a:prstDash/>').dash).toStrictEqual({ type: 'prstDash', val: undefined });
        expect(line('<a:custDash/>').dash).toStrictEqual({ type: 'custDash', ds: [] });
        expect(line('<a:miter/>').join).toStrictEqual({ type: 'miter', lim: undefined });
        expect(line('<a:miter lim="0"/>').join).toEqual({ type: 'miter', lim: 0 });
        expect(line('<a:round/>').join).toEqual({ type: 'round' });
        expect(line('<a:bevel/>').join).toEqual({ type: 'bevel' });
    });
    it('自定义线段和间隔按顺序读取，保留零值与重复项', () => {
        const result = line(`<a:custDash><a:ds d="0" sp="100000"/><x:ds/>
            <a:ds d="200000" sp="12.3456%"/><a:ds d="0" sp="100000"/></a:custDash>
            <a:miter lim="800000"/><a:headEnd/>`);
        expect(result.dash).toEqual({
            type: 'custDash',
            ds: [
                { d: 0, sp: 100000 },
                { d: 200000, sp: 12345.6 },
                { d: 0, sp: 100000 },
            ],
        });
        expect(result.join).toEqual({ type: 'miter', lim: 800000 });
    });
    it('Strict 的比例带百分号，允许大于 100%', () => {
        const result = line(
            '<a:custDash><a:ds d="350%" sp="0%"/></a:custDash><a:miter lim="800%"/>',
            DRAWINGML_MAIN_STRICT_NS,
        );
        expect(result.dash).toEqual({ type: 'custDash', ds: [{ d: 350000, sp: 0 }] });
        expect(result.join).toEqual({ type: 'miter', lim: 800000 });
    });
    it.each([
        '<a:prstDash val="Solid"/>',
        '<a:prstDash val=""/>',
        '<a:prstDash><a:ds/></a:prstDash>',
        '<a:custDash><a:ds sp="1"/></a:custDash>',
        '<a:custDash><a:ds d="0"/></a:custDash>',
        '<a:custDash><a:ds d="-1" sp="1"/></a:custDash>',
        '<a:custDash><a:ds d="1" sp="-1%"/></a:custDash>',
        '<a:custDash><a:ds d="2147483648" sp="1"/></a:custDash>',
        '<a:custDash><a:ds d="1" sp="1"><a:ds/></a:ds></a:custDash>',
        '<a:custDash><a:other/></a:custDash>',
        '<a:miter lim="-1"/>',
        '<a:miter lim="2.5"/>',
        '<a:miter><a:round/></a:miter>',
        '<a:round><a:bevel/></a:round>',
        '<a:bevel><a:miter/></a:bevel>',
        '<a:prstDash/><a:custDash/>',
        '<a:round/><a:miter/>',
        '<a:bevel/><a:custDash/>',
        '<a:tailEnd/><a:round/>',
    ])('拒绝非法的线条声明 %s', (xml) => {
        expect(() => line(xml)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
    it.each(['<a:custDash><a:ds d="0" sp="20%"/></a:custDash>', '<a:miter lim="0"/>'])(
        'Strict 拒绝裸整数 %s',
        (xml) => {
            expect(() => line(xml, DRAWINGML_MAIN_STRICT_NS)).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART' }),
            );
        },
    );
});
