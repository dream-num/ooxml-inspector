import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS as main,
    readDrawingBlipFill,
    readDrawingShapeProperties,
    DRAWINGML_MAIN_STRICT_NS as strict,
} from '../src/index.js';

function fill(body: string, ns: string = main) {
    return readXml(`<a:blipFill xmlns:a="${ns}">${body}</a:blipFill>`, (r) =>
        readDrawingBlipFill(r, r.readRoot(), ns, 'INVALID_DRAWING', '/drawing.xml'),
    );
}

describe('DrawingML 图片平铺', () => {
    it('区分省略填充模式、空 tile 和 stretch', () => {
        expect(fill('').tile).toBeUndefined();
        expect(fill('<a:stretch/>').tile).toBeUndefined();
        const empty = fill('<a:tile/>');
        expect(empty.stretch).toBeUndefined();
        expect(empty.tile).toStrictEqual({
            tx: undefined,
            ty: undefined,
            sx: undefined,
            sy: undefined,
            flip: undefined,
            algn: undefined,
        });
    });
    it('保留显式零、默认值和负比例，不为缺失属性填默认值', () => {
        expect(
            fill('<a:tile tx="0" ty="-0" sx="0" sy="-20000" flip="none" algn="tl"/>').tile,
        ).toStrictEqual({ tx: 0, ty: 0, sx: 0, sy: -20000, flip: 'none', algn: 'tl' });
        expect(fill('<a:tile sx="75000" flip="x"/>').tile).toStrictEqual({
            tx: undefined,
            ty: undefined,
            sx: 75000,
            sy: undefined,
            flip: 'x',
            algn: undefined,
        });
    });
    it('保留坐标单位、正负 EMU 边界及千分之一百分点以下精度', () => {
        expect(
            fill('<a:tile tx="-27273042329600" ty="27273042316900" sx="12.3456%" sy="50.6789%"/>')
                .tile,
        ).toMatchObject({ tx: -27273042329600, ty: 27273042316900, sx: 12345.6, sy: 50678.9 });
        expect(
            fill(
                '<a:srcRect l="30%"/><a:tile tx="3.5pt" ty="-0.25in" sx="62.5%" sy="125%" flip=" xy " algn=" ctr "/>',
                strict,
            ),
        ).toMatchObject({
            srcRect: { l: 30000 },
            tile: { tx: '3.5pt', ty: '-0.25in', sx: 62500, sy: 125000, flip: 'xy', algn: 'ctr' },
        });
    });
    it.each(['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br'])('接受矩形对齐 %s', (algn) => {
        expect(fill(`<a:tile algn="${algn}" flip="y"/>`).tile).toMatchObject({ algn, flip: 'y' });
    });
    it('忽略不同命名空间下的 tile，保留实际的 DrawingML 拉伸', () => {
        const result = fill(
            '<tile xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" sx="123"/><a:stretch><a:fillRect/></a:stretch>',
        );
        expect(result.tile).toBeUndefined();
        expect(result.stretch?.fillRect).toBeDefined();
    });
    it.each([
        '<a:tile sx="2147483648"/>',
        '<a:tile ty="27273042316901"/>',
        '<a:tile tx="-27273042329601"/>',
        '<a:tile sx="0.5"/>',
        '<a:tile sy="abc%"/>',
        '<a:tile ty="1px"/>',
        '<a:tile flip="yx"/>',
        '<a:tile algn="center"/>',
        '<a:tile/><a:tile/>',
        '<a:stretch/><a:tile/>',
        '<a:tile/><a:srcRect/>',
        '<a:tile/><a:blip/>',
        '<a:tile><a:fillRect/></a:tile>',
    ])('拒绝非法值及结构 %s', (body) => {
        expect(() => fill(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
    it('Strict 模式下比例不能是无单位整数', () => {
        expect(() => fill('<a:tile sx="100000"/>', strict)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING' }),
        );
    });
    it('在图表属性中保留调用方的错误码和路径', () => {
        const xml = `<c:spPr xmlns:a="${main}" xmlns:c="urn:chart"><a:blipFill><a:tile algn="bad"/></a:blipFill></c:spPr>`;
        expect(() =>
            readXml(xml, (r) =>
                readDrawingShapeProperties(r, r.readRoot(), main, 'INVALID_CHART', '/chart.xml'),
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }));
    });
});
