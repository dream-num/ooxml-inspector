import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    readDrawingShapeStyle,
} from '../src/index.js';

function style(body: string, ns: string = DRAWINGML_MAIN_NS) {
    return readXml(`<x:style xmlns:x="urn:host" xmlns:a="${ns}">${body}</x:style>`, (r) => {
        r.readRoot();
        return readDrawingShapeStyle(r, ns, 'INVALID_DRAWING', '/drawing.xml');
    });
}

const refs = '<a:lnRef idx="2"/><a:fillRef idx="0"/><a:effectRef idx="1"/><a:fontRef idx="minor"/>';

describe('绘图样式引用', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '按命名空间读取四项引用和可选颜色 %s',
        (ns) => {
            expect(
                style(
                    `<x:lnRef/><a:lnRef idx=" 0 "><a:schemeClr val="accent1"><a:shade val="15%"/></a:schemeClr></a:lnRef>
            <a:fillRef idx="1001"><a:srgbClr val="123456"/></a:fillRef>
            <a:effectRef idx="4294967295"/>
            <a:fontRef idx=" major "><a:schemeClr val="tx1"/></a:fontRef>`,
                    ns,
                ),
            ).toMatchObject({
                lnRef: {
                    idx: 0,
                    color: {
                        type: 'schemeClr',
                        val: 'accent1',
                        transforms: [{ type: 'shade', val: 15000 }],
                    },
                },
                fillRef: { idx: 1001, color: { type: 'srgbClr', val: '123456' } },
                effectRef: { idx: 4294967295, color: undefined },
                fontRef: { idx: 'major', color: { val: 'tx1' } },
            });
        },
    );
    it('保留 none 和零索引，不查找主题', () => {
        const props = style(refs.replace('minor', 'none'));
        expect(props.fontRef).toStrictEqual({ idx: 'none', color: undefined });
        expect(props.fillRef).toStrictEqual({ idx: 0, color: undefined });
    });
    it.each([
        '',
        refs.replace('<a:lnRef idx="2"/>', ''),
        refs.replace('<a:fontRef idx="minor"/>', ''),
        refs.replace('lnRef', 'fillRef'),
        refs.replace('effectRef', 'other'),
        `${refs}<a:fontRef idx="minor"/>`,
        refs.replace('idx="2"', ''),
        refs.replace('idx="0"', ''),
        refs.replace('idx="1"', ''),
        refs.replace('idx="minor"', ''),
        refs.replace('minor', 'Major'),
        refs.replace('minor', ''),
        refs.replace('"2"', '"-1"'),
        refs.replace('"0"', '"4294967296"'),
        refs.replace('"1"', '"0.5"'),
        refs.replace('2"/>', '2"><a:schemeClr val="lt1"/><a:schemeClr val="dk1"/></a:lnRef>'),
        refs.replace('minor"/>', 'minor"><a:other/></a:fontRef>'),
    ])('拒绝非法结构、索引或颜色 %s', (body) => {
        expect(() => style(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});
