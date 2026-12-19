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
