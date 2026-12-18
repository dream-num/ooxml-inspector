import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../src/common/namespace.js';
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

describe('非视觉属性中的超链接', () => {
    it.each([
        [DRAWINGML_MAIN_NS, OFFICE_REL_NS, OFFICE_REL_STRICT_NS],
        [DRAWINGML_MAIN_STRICT_NS, OFFICE_REL_STRICT_NS, OFFICE_REL_NS],
    ] as const)('按关系命名空间区分点击和悬停声明 %s', (main, rel, other) => {
        const props = parse(
            `<a:hlinkClick xmlns:q="${rel}" q:id="rel1" invalidUrl=" old " action="go"
                tgtFrame="_blank" tooltip="" history="0" highlightClick="true" endSnd="false">
                <v:snd/><a:snd q:embed="rel2" name="tone"/>
                ${ext('<v:creationId id="opaque"/>')}
            </a:hlinkClick>
            <a:hlinkHover xmlns:q="${other}" q:id="wrong" id="plain" history="1"/>
            ${ext('<v:creationId/>')}`,
            main,
        );
        expect(props.hlinkClick).toMatchObject({
            rId: 'rel1',
            invalidUrl: ' old ',
            action: 'go',
            tgtFrame: '_blank',
            tooltip: '',
            history: false,
            highlightClick: true,
            endSnd: false,
            snd: { embed: 'rel2', name: 'tone' },
            extLst: [{ type: 'unknown', uri }],
        });
        expect(props.hlinkClick?.extLst[0]?.node.child('creationId', ns)?.attr('id')).toBe(
            'opaque',
        );
        expect(props.hlinkHover).toMatchObject({
            rId: undefined,
            history: true,
            tooltip: undefined,
            snd: undefined,
            extLst: [],
        });
        expect(props.extLst[0]?.type).toBe('creationId');
    });

    it('区分省略链接、省略关系和显式空关系', () => {
        expect(parse('<v:hlinkClick/>')).toMatchObject({
            hlinkClick: undefined,
            hlinkHover: undefined,
        });
        expect(parse('<a:hlinkClick/>').hlinkClick).toMatchObject({
            rId: undefined,
            history: undefined,
            highlightClick: undefined,
            endSnd: undefined,
        });
        expect(
            parse(
                `<a:hlinkHover xmlns:r="${OFFICE_REL_NS}" r:id=""><a:snd r:embed=""/></a:hlinkHover>`,
            ).hlinkHover,
        ).toMatchObject({ rId: '', snd: { embed: '', name: undefined } });
    });

    it.each([
        '<a:hlinkClick/><a:hlinkClick/>',
        '<a:hlinkHover/><a:hlinkHover/>',
        '<a:hlinkClick history="yes"/>',
        '<a:hlinkClick highlightClick="2"/>',
        '<a:hlinkHover endSnd=""/>',
        '<a:hlinkClick><a:other/></a:hlinkClick>',
        '<a:hlinkClick><a:snd embed="r1"/></a:hlinkClick>',
        `<a:hlinkClick><a:snd xmlns:r="${OFFICE_REL_STRICT_NS}" r:embed="r1"/></a:hlinkClick>`,
        `<a:hlinkClick xmlns:r="${OFFICE_REL_NS}"><a:snd r:embed="r1"><a:other/></a:snd></a:hlinkClick>`,
        `<a:hlinkClick xmlns:r="${OFFICE_REL_NS}"><a:snd r:embed="r1"/><a:snd r:embed="r2"/></a:hlinkClick>`,
        `<a:hlinkClick xmlns:r="${OFFICE_REL_NS}"><a:extLst/><a:snd r:embed="r1"/></a:hlinkClick>`,
        '<a:hlinkHover><a:extLst/><a:extLst/></a:hlinkHover>',
        '<a:hlinkHover><a:extLst><a:ext/></a:extLst></a:hlinkHover>',
    ])('拒绝非法链接声明 %s', (content) => {
        expect(() => parse(content)).toThrowError(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
        );
    });
});
