import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS } from '../src/common/namespace.js';
import { readDrawingGroupShapeProperties } from '../src/main/shape-props.js';

function properties(content: string) {
    const xml = `<a:grpSpPr xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:x="urn:test">${content}</a:grpSpPr>`;
    return readXml(xml, (r) =>
        readDrawingGroupShapeProperties(
            r,
            r.readRoot(),
            DRAWINGML_MAIN_NS,
            'INVALID_DRAWING',
            '/drawing.xml',
        ),
    );
}

describe('组合形状属性的扩展列表', () => {
    it('区分省略和显式空列表', () => {
        expect(properties('').extLst).toBeUndefined();
        expect(properties('<a:extLst/>').extLst).toEqual([]);
    });

    it('未知扩展保留 URI 和独立节点', () => {
        const ext = '<a:ext uri="urn:unknown"><x:data v="42"/></a:ext>';
        const { extLst } = properties(`<a:extLst>${ext}</a:extLst>`);
        expect(extLst).toMatchObject([{ type: 'unknown', uri: 'urn:unknown' }]);
        expect(extLst?.[0]?.node.rawStr()).toBe(ext);
    });

    it.each([
        ['<a:extLst><a:ext/></a:extLst>', /Missing required uri/],
        ['<a:extLst/><a:extLst/>', /Duplicate <a:extLst>/],
    ] as const)('拒绝非法扩展列表 %s', (xml, message) => {
        expect(() => properties(xml)).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_DRAWING',
                path: '/drawing.xml',
                message: expect.stringMatching(message),
            }),
        );
    });
});
