import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_MAIN_NS as main,
    readDrawingBlipFill,
    DRAWINGML_MAIN_STRICT_NS as strict,
} from '../src/index.js';

const dpiUri = '{28A0092B-C50C-407E-A947-70E740481C1C}';
const a14 = 'http://schemas.microsoft.com/office/drawing/2010/main';

function parse(body: string, ns: string = main) {
    return readXml(
        `<a:blipFill xmlns:a="${ns}" xmlns:x="${a14}" dpi="300">
            <a:blip cstate="screen">${body}</a:blip><a:stretch/>
        </a:blipFill>`,
        (r) => readDrawingBlipFill(r, r.readRoot(), ns, 'INVALID_CHART', '/chart.xml'),
    );
}

function extension(body: string, uri = dpiUri) {
    return `<a:extLst><a:ext uri="${uri}">${body}</a:ext></a:extLst>`;
}

describe('图片压缩扩展', () => {
    it('区分没有扩展和元素省略 val，保留填充 DPI 与图片压缩状态', () => {
        expect(parse('').blip?.extLst).toEqual([]);
        expect(parse('<a:extLst/>').blip?.extLst).toEqual([]);
        const fill = parse(extension('<x:useLocalDpi/>'));
        expect(fill.dpi).toBe(300);
        expect(fill.stretch).toBeDefined();
        expect(fill.blip?.cstate).toBe('screen');
        expect(fill.blip?.extLst).toStrictEqual([
            { type: 'useLocalDpi', uri: dpiUri, val: undefined },
        ]);
    });

    it.each([
        ['1', true],
        ['true', true],
        ['0', false],
        [' false ', false],
    ] as const)('Strict 下读取布尔值 %s 和规范示例的不带花括号 URI', (raw, val) => {
        const uri = '28A0092B-C50C-407e-A947-70E740481C1C';
        const result = parse(extension(`<x:useLocalDpi val="${raw}"/>`, uri), strict);
        expect(result.blip?.extLst).toEqual([{ type: 'useLocalDpi', uri, val }]);
    });

    it('允许重复的图片效果，按原顺序保留两侧未知扩展及命名空间', () => {
        const uri = dpiUri.toLowerCase();
        const fill = parse(`<a:grayscl/><a:lum bright="45000"/><a:grayscl/>
            <a:extLst>
                <a:ext uri="other"><x:useLocalDpi val="unrelated"/></a:ext>
                <a:ext uri=" ${uri} "><x:useLocalDpi val="0"/></a:ext>
                <a:ext uri=""/>
            </a:extLst>`);
        const list = fill.blip?.extLst;
        expect(list).toMatchObject([
            { type: 'unknown', uri: 'other' },
            { type: 'useLocalDpi', uri, val: false },
            { type: 'unknown', uri: '' },
        ]);
        const first = list?.[0];
        if (first?.type !== 'unknown') expect.unreachable();
        expect(first.node.child('useLocalDpi', a14)?.attr('val')).toBe('unrelated');
        expect(() => JSON.stringify(fill)).not.toThrow();
    });

    it.each([
        '<a:extLst/><a:blur/>',
        '<a:extLst/><a:extLst/>',
        '<a:unknown/>',
        '<a:extLst><a:ext/></a:extLst>',
        '<a:extLst><a:bad/></a:extLst>',
        extension(''),
        extension('<a:useLocalDpi/>'),
        extension('<x:other/>'),
        extension('<x:useLocalDpi/><x:useLocalDpi/>'),
        extension('<x:useLocalDpi><x:other/></x:useLocalDpi>'),
        extension('<x:useLocalDpi val=""/>'),
        extension('<x:useLocalDpi val="2"/>'),
        extension('<x:useLocalDpi val="True"/>'),
    ])('拒绝非法图片子元素 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                name: 'DrawingMlError',
                code: 'INVALID_CHART',
                path: '/chart.xml',
            }),
        );
    });
});

describe('SVG 原图扩展', () => {
    const uri = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
    const svg = (attrs: string) =>
        `<s:svgBlip xmlns:s="http://schemas.microsoft.com/office/drawing/2016/SVG/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ${attrs}/>`;
    it.each([main, strict])('在 %s 宿主保留 SVG 独立引用、重复扩展、未知项和 GUID 拼写', (ns) => {
        const id = uri.toLowerCase();
        const body = `<a:extLst><a:ext uri="${id}">${svg('r:embed="image"')}</a:ext><a:ext uri="other">${svg('')}</a:ext><a:ext uri="${uri}">${svg('r:link="link"')}</a:ext><a:ext uri="${uri}">${svg('r:embed="" r:link="file"')}</a:ext></a:extLst>`;
        const blip = parse(body, ns).blip;
        expect(blip?.embed).toBeUndefined();
        expect(blip?.extLst).toMatchObject([
            { type: 'svgBlip', uri: id, embed: 'image', link: undefined },
            { type: 'unknown', uri: 'other', node: expect.anything() },
            { type: 'svgBlip', uri, embed: undefined, link: 'link' },
            { type: 'svgBlip', uri, embed: '', link: 'file' },
        ]);
    });
    it.each([
        '',
        svg(''),
        svg('r:embed=""'),
        svg('r:link=""'),
        svg('r:link="" r:embed=""'),
        svg('embed="x"'),
        svg('r:embed="x"') + svg('r:link="y"'),
        '<x:svgBlip/>',
        svg('r:embed="z"').replace('/>', '><s:child/></s:svgBlip>'),
    ])('已知扩展载荷无效时保留宿主错误码和路径 %#', (body) => {
        expect(() => parse(extension(body, uri))).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/chart.xml' }),
        );
    });
});
