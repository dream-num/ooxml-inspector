import { DRAWINGML_CHART_NS, DRAWINGML_MAIN_NS, DrawingMlError } from '@ooxml-inspector/drawingml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PRESENTATION_NS,
} from '../../../src/common/namespace.js';
import { openPresentation } from '../../../src/facade/presentation/index.js';
import { FSlide } from '../../../src/facade/slide/index.js';

function rel(id: string, kind: string, target: string, external = false, ns = OFFICE_REL_NS) {
    return `<Relationship Id="${id}" Type="${ns}/${kind}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
}
function rels(body: string) {
    return strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );
}
function nv(kind: string) {
    return `<p:nv${kind}Pr><p:cNvPr id="1" name=""/><p:cNv${kind}Pr/><p:nvPr/></p:nv${kind}Pr>`;
}
const group = `${nv('GrpSp')}<p:grpSpPr/>`;
function frame(id: string, prefix = 'c') {
    return `<p:graphicFrame>${nv('GraphicFrame')}<p:xfrm/><a:graphic><a:graphicData uri="data"><${prefix}:chart r:id="${id}"/></a:graphicData></a:graphic></p:graphicFrame>`;
}
function slide(objects = '') {
    return strToU8(
        `<p:sld xmlns:p="${PRESENTATION_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:c="${DRAWINGML_CHART_NS}" xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><p:cSld><p:spTree>${group}${objects}</p:spTree></p:cSld></p:sld>`,
    );
}
const chart = strToU8(
    `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart></c:chartSpace>`,
);
function deck(
    options: {
        secondRel?: string;
        second?: Uint8Array;
        objects?: string;
        chartRel?: string;
        chartB?: Uint8Array;
    } = {},
) {
    return openPresentation(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            '_rels/.rels': rels(rel('root', 'officeDocument', 'deck.xml')),
            'deck.xml': strToU8(
                `<p:presentation xmlns:p="${PRESENTATION_NS}" xmlns:r="${OFFICE_REL_NS}"><p:sldIdLst><p:sldId id="500" r:id="first"/><p:sldId id="256" r:id="second"/></p:sldIdLst><p:notesSz cx="1" cy="1"/></p:presentation>`,
            ),
            '_rels/deck.xml.rels': rels(
                (options.secondRel ?? rel('second', 'slide', 'second.xml')) +
                    rel('first', 'slide', 'pages/one.xml', false, OFFICE_REL_STRICT_NS),
            ),
            'pages/one.xml': slide(options.objects),
            'second.xml': options.second ?? slide(frame('other')),
            'pages/_rels/one.xml.rels': rels(
                rel('a', 'chart', '../a.xml') + (options.chartRel ?? rel('b', 'chart', '../b.xml')),
            ),
            '_rels/second.xml.rels': rels(
                rel('other', 'chart', 'A.XML', false, OFFICE_REL_STRICT_NS),
            ),
            'a.xml': chart,
            'b.xml': options.chartB ?? chart,
        }),
    );
}

describe('幻灯片按需加载', () => {
    it('按文档顺序与 ID 复用门面，按规范路径共享底层模型', () => {
        const pres = deck({ secondRel: rel('second', 'slide', 'PAGES/ONE.XML') });
        for (const index of [-1, 2, 0.5, Number.NaN, Number.POSITIVE_INFINITY])
            expect(pres.slideAt(index)).toBeUndefined();
        expect(pres.slideById(1)).toBeUndefined();
        const second = pres.slideById(256);
        const first = pres.slideAt(0);
        if (!first || !second) expect.fail('缺少幻灯片');
        expect(first).toBeInstanceOf(FSlide);
        expect(first).not.toBe(second);
        expect(first.parts.slide).toBe(second.parts.slide);
        expect(first.path).toBe('/pages/one.xml');
        expect(first.rawPart).toBe(first.parts.slide.rawPart);
        expect(first.xmlDocument()).toBe(second.parts.slide.xmlDocument());
        expect(first.parts.charts()).toEqual([]);
        const all = pres.slides();
        expect(all.map((s) => [s.index, s.slideId])).toEqual([
            [0, 500],
            [1, 256],
        ]);
        expect(all[0]).toBe(first);
        expect(all[1]).toBe(second);
        expect(pres.slides()).toBe(all);
    });
    it('损坏的第二页不影响元数据和第一页，失败后再次解析', () => {
        const pres = deck({ second: strToU8('<bad/>') });
        expect(pres.slideCount).toBe(2);
        expect(pres.slideAt(0)?.slideId).toBe(500);
        const part = pres.rawPackage.part('/second.xml');
        if (!part) expect.fail('缺少第二页');
        const spy = vi.spyOn(part, 'bytes');
        for (const read of [() => pres.slideById(256), () => pres.slides()]) {
            expect(read).toThrow(
                expect.objectContaining({ code: 'INVALID_SLIDE', path: '/second.xml' }),
            );
        }
        expect(spy).toHaveBeenCalledTimes(2);
    });
    it.each([
        ['', '/deck.xml'],
        [rel('second', 'slide', 'https://example.com/page', true), '/deck.xml'],
        [rel('second', 'chart', 'second.xml'), '/deck.xml'],
        [rel('second', 'slide', 'missing.xml'), '/missing.xml'],
    ])('访问时拒绝无效幻灯片关系 #%#', (secondRel, path) => {
        const pres = deck({ secondRel });
        expect(pres.slideAt(0)?.slideId).toBe(500);
        for (const read of [
            () => pres.slideAt(1),
            () => pres.slideById(256),
            () => pres.slides(),
        ]) {
            expect(read).toThrow(
                expect.objectContaining({ name: 'PptxError', code: 'MISSING_SLIDE_PART', path }),
            );
        }
    });
    it('递归汇总组合和所有兼容分支，保留重复、忽略扩展图表并跨页复用', () => {
        const objects = `${frame('a')}<p:grpSp>${group}${frame('b')}<mc:AlternateContent>
        <mc:Choice Requires="cx">${frame('ignored', 'cx')}${frame('b')}</mc:Choice>
        <mc:Choice Requires="c">${frame('a')}</mc:Choice>
        <mc:Fallback><p:grpSp>${group}${frame('b')}</p:grpSp></mc:Fallback>
        </mc:AlternateContent></p:grpSp>${frame('a')}`;
        const [one, two] = deck({ objects }).slides();
        if (!one || !two) expect.fail('缺少幻灯片');
        const charts = one.parts.charts();
        expect(charts.map((c) => c.path)).toEqual([
            '/a.xml',
            '/b.xml',
            '/b.xml',
            '/a.xml',
            '/b.xml',
            '/a.xml',
        ]);
        expect(charts[1]).toBe(charts[2]);
        expect(charts[0]).toBe(two.parts.charts()[0]);
        expect(one.parts.charts()).toBe(charts);
    });
    it.each([
        ['', '/pages/one.xml'],
        [rel('b', 'chart', 'https://example.com/chart', true), '/pages/one.xml'],
        [rel('b', 'slide', '../b.xml'), '/pages/one.xml'],
        [rel('b', 'chart', '../missing.xml'), '/missing.xml'],
    ])('回退分支图表关系无效时不缓存部分结果 #%#', (chartRel, path) => {
        const objects = `<mc:AlternateContent><mc:Choice Requires="c">${frame('a')}</mc:Choice><mc:Fallback>${frame('b')}</mc:Fallback></mc:AlternateContent>`;
        const first = deck({ objects, chartRel }).slideAt(0);
        if (!first) expect.fail('缺少第一页');
        const spy = vi.spyOn(first.rawPart, 'relationship');
        for (let i = 0; i < 2; i++)
            expect(() => first.parts.charts()).toThrow(
                expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_CHART', path }),
            );
        expect(spy.mock.calls.filter(([id]) => id === 'b').length).toBeGreaterThanOrEqual(2);
    });
    it('透传图表解析错误，失败的图表不写入缓存', () => {
        const pres = deck({ objects: frame('b'), chartB: strToU8('<bad/>') });
        const first = pres.slideAt(0);
        const part = pres.rawPackage.part('/b.xml');
        if (!first || !part) expect.fail('缺少幻灯片或图表');
        const spy = vi.spyOn(part, 'bytes');
        for (let i = 0; i < 2; i++) expect(() => first.parts.charts()).toThrow(DrawingMlError);
        expect(spy).toHaveBeenCalledTimes(2);
    });
});
