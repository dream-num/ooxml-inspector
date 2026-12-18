import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { OpcError } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { FSlide } from '../../../src/facade/slide/index.js';
import { chartEx, chartExRel, deck, frame, graphicFrame, group, rel, slide } from './slide-deck.js';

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

describe('扩展图表按需加载', () => {
    it('扩展图表缺少必填 r:id 时按宿主幻灯片结构错误失败且可重试', () => {
        const pres = deck({ objects: graphicFrame('<cx:chart/>') });
        const part = pres.rawPackage.part('/pages/one.xml');
        if (!part) expect.fail('缺少第一页');
        const spy = vi.spyOn(part, 'bytes');
        for (let i = 0; i < 2; i++)
            expect(() => pres.slideAt(0)).toThrow(
                expect.objectContaining({
                    name: 'PptxError',
                    code: 'INVALID_SLIDE',
                    path: part.path,
                }),
            );
        expect(spy).toHaveBeenCalledTimes(2);
    });

    it('按声明顺序遍历组合和全部分支，保留重复引用并按规范路径跨页共享', () => {
        const x = frame('x', 'cx');
        const y = frame('y', 'cx');
        const objects = `${x}${frame('a')}<p:grpSp>${group}${y}<mc:AlternateContent>
            <mc:Choice Requires="cx">${y}${x}</mc:Choice>
            <mc:Choice Requires="c">${x}</mc:Choice>
            <mc:Fallback>${y}</mc:Fallback>
        </mc:AlternateContent></p:grpSp>`;
        const [one, two] = deck({
            objects,
            chartRel: chartExRel('x', '../ex.xml') + chartExRel('y', '../b.xml'),
            chartB: chartEx,
            second: slide(frame('alias', 'cx')),
        }).slides();
        if (!one || !two) expect.fail('缺少幻灯片');
        const charts = one.parts.chartExs();
        expect(charts.map((c) => c.path)).toEqual([
            '/ex.xml',
            '/b.xml',
            '/b.xml',
            '/ex.xml',
            '/ex.xml',
            '/b.xml',
        ]);
        expect(one.parts.chartExs()).toBe(charts);
        expect(charts[1]).toBe(charts[2]);
        expect(two.parts.chartExs()[0]).toBe(charts[0]);
        const [obj] = two.objects();
        if (obj?.kind !== 'graphicFrame') expect.fail('缺少图形框架');
        expect(obj.chartEx()).toBe(charts[0]);
        expect(one.parts.charts().map((c) => c.path)).toEqual(['/a.xml']);
        expect(two.parts.charts()).toEqual([]);
    });

    it.each([
        ['', '/pages/one.xml'],
        [rel('bad', 'chart', '../ex.xml'), '/pages/one.xml'],
        [rel('bad', 'chartEx', '../ex.xml'), '/pages/one.xml'],
        [chartExRel('bad', 'https://example.com/chart', true), '/pages/one.xml'],
        [chartExRel('bad', '../missing.xml'), '/missing.xml'],
    ])('扩展图表 r:id 对应的关系缺失或无效时可重试 #%#', (badRel, path) => {
        const first = deck({
            objects: frame('ok', 'cx') + frame('bad', 'cx'),
            chartRel: chartExRel('ok', '../ex.xml') + badRel,
        }).slideAt(0);
        const obj = first?.objects()[1];
        if (!first || obj?.kind !== 'graphicFrame') expect.fail('缺少扩展图表');
        const lookup = vi.spyOn(first.rawPart, 'relationship');
        for (const read of [first.parts.chartExs, first.parts.chartExs, () => obj.chartEx()]) {
            expect(read).toThrow(
                expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_CHART', path }),
            );
        }
        expect(lookup.mock.calls.filter(([id]) => id === 'bad').length).toBeGreaterThanOrEqual(3);
    });

    it('原样透出 OPC 错误，重试成功后缓存完整数组', () => {
        const first = deck({
            objects: frame('ex', 'cx'),
            chartRel: chartExRel('ex', '../ex.xml'),
        }).slideAt(0);
        if (!first) expect.fail('缺少第一页');
        const failure = new OpcError('INVALID_RELS', '关系损坏');
        vi.spyOn(first.rawPart, 'resolveRel').mockImplementationOnce(() => {
            throw failure;
        });
        expect(first.parts.chartExs).toThrow(expect.toSatisfy((error) => error === failure));
        const charts = first.parts.chartExs();
        expect(charts.map((c) => c.path)).toEqual(['/ex.xml']);
        expect(first.parts.chartExs()).toBe(charts);
    });

    it.each([
        ['<bad/>', DrawingMlError],
        ['<bad', XmlError],
    ] as const)('透传扩展图表解析错误且不缓存失败结果 #%#', (xml, error) => {
        const pres = deck({
            objects: frame('ex', 'cx'),
            chartRel: chartExRel('ex', '../b.xml'),
            chartB: strToU8(xml),
        });
        const first = pres.slideAt(0);
        const obj = first?.objects()[0];
        const part = pres.rawPackage.part('/b.xml');
        if (!first || obj?.kind !== 'graphicFrame' || !part) expect.fail('缺少扩展图表');
        const spy = vi.spyOn(part, 'bytes');
        expect(() => obj.chartEx()).toThrow(error);
        expect(first.parts.chartExs).toThrow(
            error === XmlError
                ? XmlError
                : expect.objectContaining({ code: 'INVALID_CHART', path: '/b.xml' }),
        );
        expect(spy).toHaveBeenCalledTimes(2);
    });
});
