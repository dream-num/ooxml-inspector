import { strToU8 } from 'fflate';
import { expect, it, vi } from 'vitest';
import { OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { deck, graphicFrame, group, nv, rel, slide } from './slide-deck.js';

function ole(id?: string, source = 'embed') {
    return `<p:oleObj${id === undefined ? '' : ` r:id="${id}"`}><p:${source}/><p:pic>${nv('Pic')}<p:blipFill/><p:spPr/></p:pic></p:oleObj>`;
}
function branches(choice: string, fallback: string) {
    return `<mc:AlternateContent><mc:Choice Requires="cx">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
}
it.each([true, false])(
    '按声明顺序遍历组合、形状树及图形数据的所有分支，保留同一目标的多次引用，Strict=%s',
    (strict) => {
        const objects = branches(
            `<p:grpSp>${group}${graphicFrame(branches(ole('two'), ole('one')))}</p:grpSp>`,
            graphicFrame(ole('alias')),
        );
        const pres = deck({
            first: slide(objects, strict),
            chartRel:
                rel('one', 'oleObject', '../a.xml', false, OFFICE_REL_STRICT_NS) +
                rel('two', 'package', '../b.xml') +
                rel('alias', 'package', '../B.XML'),
            chartB: strToU8('not XML'),
        });
        const b = pres.rawPackage.part('/b.xml');
        const page = pres.slideAt(0);
        if (!b || !page) expect.fail('缺少嵌入目标或幻灯片');
        const bytes = vi.spyOn(b, 'bytes');
        const targets = page.parts.embeddedObjects();
        expect(targets.map((p) => p.path)).toEqual(['/b.xml', '/a.xml', '/b.xml']);
        expect(targets[0]).toBe(b);
        expect(targets[2]).toBe(b);
        expect(page.parts.embeddedObjects()).toBe(targets);
        expect(bytes).not.toHaveBeenCalled();
    },
);
it('跳过无关系属性的声明、链接对象、外部目标与未引用关系', () => {
    const objects = graphicFrame(branches(ole(), ole('unused', 'link')) + ole('ext'));
    const page = deck({
        objects,
        chartRel:
            rel('unused', 'package', '../a.xml') +
            rel('ext', 'oleObject', 'https://example.org/object', true) +
            rel('extra', 'package', '../b.xml'),
    }).slideAt(0);
    expect(page?.parts.embeddedObjects()).toEqual([]);
});
it.each([
    ['missing', '/pages/one.xml'],
    ['a', '/pages/one.xml'],
    ['bad', '/absent.bin'],
    ['', '/pages/one.xml'],
])('关系 %s 非法或缺失时按需报错，不缓存部分结果', (id, path) => {
    const page = deck({
        objects: graphicFrame(ole('ok') + branches(ole(id), ole('ok'))),
        chartRel: rel('ok', 'package', '../a.xml') + rel('bad', 'oleObject', '../absent.bin'),
    }).slideAt(0);
    if (!page) expect.fail('缺少幻灯片');
    const lookup = vi.spyOn(page.rawPart, 'relationship');
    expect(page.parts.charts()).toEqual([]);
    for (let i = 0; i < 2; i++) {
        lookup.mockClear();
        expect(() => page.parts.embeddedObjects()).toThrow(
            expect.objectContaining({ code: 'INVALID_SLIDE', path }),
        );
        expect(lookup).toHaveBeenCalledWith('ok');
    }
});
