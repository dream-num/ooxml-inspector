import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { strToU8 } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { FSlide } from '../../../src/facade/slide/index.js';
import { deck, frame, group, rel } from './slide-deck.js';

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
