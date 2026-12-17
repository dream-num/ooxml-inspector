import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
    readNonVisualDrawingProps,
} from '../src/index.js';

const uri = '{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}';
const ns = 'http://schemas.microsoft.com/office/drawing/2014/main';
const guid = '{6E1F9DFE-B1A0-7E4F-A4E1-51467117F038}';

function parse(content: string, main = DRAWINGML_MAIN_NS) {
    return readXml(
        `<x:cNvPr xmlns:x="urn:host" xmlns:a="${main}" xmlns:v="${ns}" id="7" name="Box">${content}</x:cNvPr>`,
        (r) => readNonVisualDrawingProps(r, r.readRoot(), main, 'INVALID_DRAWING', '/drawing.xml'),
    );
}

function ext(content: string) {
    return `<a:extLst><a:ext uri="${uri}">${content}</a:ext></a:extLst>`;
}

describe('非视觉绘图属性', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '按命名空间读取创建标识和相邻扩展 %s',
        (main) => {
            const props = parse(
                `<a:hlinkClick/><a:hlinkHover/><a:extLst>
                    <a:ext uri="other"><v:creationId id="unrelated"/></a:ext>
                    <a:ext uri=" ${uri.toLowerCase()} "><v:creationId id=" ${guid} "/></a:ext>
                    <a:ext uri=""/>
                    <a:ext uri="${uri}"><v:creationId/></a:ext>
                </a:extLst>`,
                main,
            );
            expect(props).toMatchObject({
                id: 7,
                name: 'Box',
                extLst: [
                    { type: 'unknown', uri: 'other' },
                    { type: 'creationId', uri: uri.toLowerCase(), id: guid },
                    { type: 'unknown', uri: '' },
                    { type: 'creationId', uri, id: undefined },
                ],
            });
            const first = props.extLst[0];
            if (first?.type !== 'unknown') expect.unreachable();
            expect(first.node.child('creationId', ns)?.attr('id')).toBe('unrelated');
            expect(() => JSON.stringify(props)).not.toThrow();
        },
    );

    it('省略扩展列表或列表为空时没有扩展条目', () => {
        expect(parse('').extLst).toEqual([]);
        expect(parse('<a:extLst/>').extLst).toEqual([]);
    });

    it.each([
        '<a:extLst/><a:extLst/>',
        '<a:hlinkHover/><a:hlinkClick/>',
        '<a:extLst/><a:hlinkHover/>',
        '<a:other/>',
        '<a:extLst><a:ext/></a:extLst>',
        '<a:extLst><a:other/></a:extLst>',
        ext(''),
        ext('<a:creationId/>'),
        ext('<v:other/>'),
        ext('<v:creationId/><v:creationId/>'),
        ext('<v:creationId><v:child/></v:creationId>'),
        ext('<v:creationId id=""/>'),
        ext(`<v:creationId id="${guid.toLowerCase()}"/>`),
        ext(`<v:creationId id="${guid.slice(1, -1)}"/>`),
    ])('拒绝非法非视觉属性子树 %s', (content) => {
        expect(() => parse(content)).toThrow(DrawingMlError);
        expect(() => parse(content)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/drawing.xml',
            }),
        );
    });
});
