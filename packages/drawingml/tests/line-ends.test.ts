import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    readDrawingLineProperties,
} from '../src/index.js';

function line(content: string, ns: string = DRAWINGML_MAIN_NS) {
    return readXml(`<a:ln xmlns:a="${ns}" xmlns:x="urn:other">${content}</a:ln>`, (r) =>
        readDrawingLineProperties(r, r.readRoot(), ns, 'INVALID_CHART', '/chart.xml'),
    );
}

describe('线条两端的装饰', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '区分省略、空元素和显式声明 %s',
        (ns) => {
            expect(line('<x:headEnd/>', ns)).toMatchObject({
                headEnd: undefined,
                tailEnd: undefined,
            });
            const ln = line(
                '<a:round/><a:headEnd/><a:tailEnd type=" none " w=" med " len="sm"/><a:extLst/>',
                ns,
            );
            expect(ln.headEnd).toStrictEqual({ type: undefined, w: undefined, len: undefined });
            expect(ln.tailEnd).toStrictEqual({ type: 'none', w: 'med', len: 'sm' });
        },
    );
    it.each(['triangle', 'oval', 'diamond', 'stealth', 'arrow'])(
        '保留 %s 和独立的宽度、长度',
        (type) => {
            expect(line(`<a:headEnd type="${type}" w="lg"/><a:tailEnd len="lg"/>`)).toMatchObject({
                headEnd: { type, w: 'lg', len: undefined },
                tailEnd: { type: undefined, w: undefined, len: 'lg' },
            });
        },
    );
    it.each([
        '<a:headEnd type=""/>',
        '<a:tailEnd type="Triangle"/>',
        '<a:headEnd type="open"/>',
        '<a:headEnd w="wide"/>',
        '<a:tailEnd len="mid"/>',
        '<a:tailEnd len=""/>',
        '<a:headEnd><a:other/></a:headEnd>',
        '<a:headEnd/><a:headEnd/>',
        '<a:tailEnd/><a:tailEnd/>',
        '<a:tailEnd/><a:headEnd/>',
        '<a:extLst/><a:tailEnd/>',
        '<a:headEnd/><a:prstDash val="dot"/>',
    ])('拒绝非法线端并保留宿主错误信息 %s', (content) => {
        expect(() => line(content)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});
