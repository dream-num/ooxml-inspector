import { strToU8 } from 'fflate';
import { expect, it, vi } from 'vitest';
import { OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { deck, graphicFrame, group, nv, rel, slide } from './slide-deck.js';

function pic(blip: string) {
    return `<p:pic>${nv('Pic')}<p:blipFill>${blip}</p:blipFill><p:spPr/></p:pic>`;
}
function image(id: string) {
    return pic(`<a:blip r:embed="${id}"/>`);
}
it.each([true, false])(
    '按顺序遍历组合、兼容分支和 OLE 预览，复用目标且不读图片，Strict=%s',
    (strict) => {
        const preview = graphicFrame(
            `<p:oleObj r:id="unrelated"><p:embed/>${image('second')}</p:oleObj>`,
        );
        const children = `<p:grpSp>${group}<mc:AlternateContent><mc:Choice Requires="cx">${image('first')}</mc:Choice><mc:Fallback>${preview}</mc:Fallback></mc:AlternateContent></p:grpSp>${image('alias')}`;
        const pres = deck({
            first: slide(children, strict),
            chartRel:
                rel('first', 'image', '../b.xml', false, OFFICE_REL_STRICT_NS) +
                rel('second', 'image', '../a.xml') +
                rel('alias', 'image', '../B.XML'),
            chartB: strToU8('not XML'),
        });
        const b = pres.rawPackage.part('/b.xml');
        const page = pres.slideAt(0);
        if (!page || !b) expect.fail('缺少图片或幻灯片');
        const bytes = vi.spyOn(b, 'bytes');
        const targets = page.parts.embeddedPictures();
        expect(targets.map((p) => p.path)).toEqual(['/b.xml', '/a.xml', '/b.xml']);
        expect(targets[0]).toBe(b);
        expect(targets[2]).toBe(b);
        expect(page.parts.embeddedPictures()).toBe(targets);
        expect(bytes).not.toHaveBeenCalled();
    },
);
it('省略主图片、链接和仅由扩展引用的图片不计入直接嵌入列表', () => {
    const svg =
        '<a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="svg"/></a:ext></a:extLst></a:blip>';
    const objects =
        pic('') +
        pic('<a:blip r:link="linked"/>') +
        pic(svg) +
        pic('<a:blip r:link="missing" r:embed="svg"/>');
    const page = deck({
        objects,
        chartRel: rel('linked', 'image', '../a.xml') + rel('svg', 'image', '../b.xml'),
    }).slideAt(0);
    expect(page?.parts.embeddedPictures().map((p) => p.path)).toEqual(['/b.xml']);
});
it.each([
    ['missing', '/pages/one.xml'],
    ['', '/pages/one.xml'],
    ['a', '/pages/one.xml'],
    ['external', '/pages/one.xml'],
    ['bad', '/missing.png'],
])('嵌入引用 %s 异常时按需报错，失败可重试', (id, path) => {
    const page = deck({
        objects: image('ok') + image(id),
        chartRel:
            rel('ok', 'image', '../a.xml') +
            rel('external', 'image', 'https://example.org/image', true) +
            rel('bad', 'image', '../missing.png'),
    }).slideAt(0);
    if (!page) expect.fail('缺少幻灯片');
    const lookup = vi.spyOn(page.rawPart, 'relationship');
    expect(page.parts.shapeMedia()).toEqual([]);
    for (let i = 0; i < 2; i++) {
        lookup.mockClear();
        expect(() => page.parts.embeddedPictures()).toThrow(
            expect.objectContaining({ code: 'INVALID_SLIDE', path }),
        );
        expect(lookup).toHaveBeenCalledWith('ok');
    }
});

function svgEntry(attrs: string) {
    return `<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><s:svgBlip xmlns:s="http://schemas.microsoft.com/office/drawing/2016/SVG/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ${attrs}/></a:ext>`;
}
function svgPicture(entries: string, main = '') {
    return pic(`<a:blip ${main}><a:extLst>${entries}</a:extLst></a:blip>`);
}
it.each([false, true])(
    '按分支与扩展声明顺序收集嵌入 SVG，独立缓存主图与原图，Strict=%s',
    (strict) => {
        const first = svgPicture(
            svgEntry('r:embed="svg"') + svgEntry('r:link="linked"') + svgEntry('r:embed="second"'),
            'r:embed="main"',
        );
        const preview = graphicFrame(
            `<p:oleObj r:id="object"><p:embed/>${svgPicture(svgEntry('r:embed="alias"'))}</p:oleObj>`,
        );
        const pres = deck({
            first: slide(
                `<p:grpSp>${group}<mc:AlternateContent><mc:Choice Requires="cx">${first}</mc:Choice><mc:Fallback>${preview}</mc:Fallback></mc:AlternateContent></p:grpSp>`,
                strict,
            ),
            chartRel:
                rel('svg', 'image', '../b.xml', false, OFFICE_REL_STRICT_NS) +
                rel('second', 'image', '../a.xml') +
                rel('alias', 'image', '../B.XML') +
                rel('main', 'image', '../ex.xml'),
            chartB: strToU8('opaque'),
        });
        const page = pres.slideAt(0);
        const target = pres.rawPackage.part('/b.xml');
        if (!page || !target) expect.fail('缺少幻灯片或原图');
        const bytes = vi.spyOn(target, 'bytes');
        const items = page.parts.embeddedSvgPictures();
        expect(items.map((p) => p.path)).toEqual(['/b.xml', '/a.xml', '/b.xml']);
        expect(items[0]).toBe(target);
        expect(items[2]).toBe(target);
        expect(page.parts.embeddedSvgPictures()).toBe(items);
        expect(page.parts.embeddedPictures().map((p) => p.path)).toEqual(['/ex.xml']);
        expect(bytes).not.toHaveBeenCalled();
    },
);
it.each([
    ['missing', '/pages/one.xml'],
    ['a', '/pages/one.xml'],
    ['outside', '/pages/one.xml'],
    ['dangling', '/missing.svg'],
])('SVG 关系 %s 失败不影响主图片，失败可重试', (id, path) => {
    const page = deck({
        objects: svgPicture(svgEntry('r:embed="ok"') + svgEntry(`r:embed="${id}"`), 'r:embed="ok"'),
        chartRel:
            rel('ok', 'image', '../b.xml') +
            rel('outside', 'image', 'https://example.org/image.svg', true) +
            rel('dangling', 'image', '../missing.svg'),
    }).slideAt(0);
    if (!page) expect.fail('缺少幻灯片');
    expect(page.parts.embeddedPictures()).toHaveLength(1);
    const lookup = vi.spyOn(page.rawPart, 'relationship');
    for (let i = 0; i < 2; i++) {
        lookup.mockClear();
        expect(() => page.parts.embeddedSvgPictures()).toThrowError(
            expect.objectContaining({ code: 'INVALID_SLIDE', path }),
        );
        expect(lookup).toHaveBeenCalledWith('ok');
    }
});
