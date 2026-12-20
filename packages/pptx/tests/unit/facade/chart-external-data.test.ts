import { DRAWINGML_CHART_NS, DRAWINGML_CHART_STRICT_NS } from '@ooxml-inspector/drawingml';
import { strFromU8, strToU8 } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { chartEx, chartExRel, deck, frame, rel, rels } from './slide-deck.js';

function sample(links: string, strict = false, id: string | null = 'ref') {
    const ordinary = strToU8(
        `<c:chartSpace xmlns:c="${strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}" xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart>${id === null ? '' : `<c:externalData r:id="${id}"/>`}</c:chartSpace>`,
    );
    const extendedChart = strToU8(
        strFromU8(chartEx).replace(
            '<chartData>',
            `<chartData>${id === null ? '' : `<externalData xmlns:r="${OFFICE_REL_NS}" r:id="${id}"/>`}`,
        ),
    );
    const pres = deck({
        objects: frame('b') + frame('cx', 'cx'),
        chartB: ordinary,
        extendedChart,
        chartRel: rel('b', 'chart', '../b.xml') + chartExRel('cx', '../ex.xml'),
        extraParts: {
            '_rels/b.xml.rels': rels(links),
            '_rels/ex.xml.rels': rels(links),
            'payload.xml': strToU8('opaque'),
        },
    });
    const parts = pres.slideAt(0)?.parts;
    const chart = parts?.charts()[0];
    const extended = parts?.chartExs()[0];
    if (!chart || !extended) throw new Error('缺少图表');
    return { pres, charts: [chart, extended] };
}
it.each(['package', 'oleObject'])(
    '仅沿显式声明读取 %s 包内目标，复用 OPC 实例且不解析载荷',
    (kind) => {
        for (const strict of [false, true]) {
            const { pres, charts } = sample(
                rel('unused', 'package', 'unused.xml') +
                    rel(
                        'ref',
                        kind,
                        'PAYLOAD.XML',
                        false,
                        strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS,
                    ),
                strict,
            );
            const target = pres.rawPackage.part('/payload.xml');
            expect(target).toBeDefined();
            for (const chart of charts) {
                expect(pres.parts.chartExternalData(chart)).toBe(target);
                expect(pres.parts.chartExternalData(chart)).toBe(target);
            }
        }
    },
);
it('未声明时不猜测包关系，合法外部链接不访问网络', () => {
    for (const { pres, charts } of [
        sample(rel('ref', 'package', 'payload.xml'), false, null),
        sample(rel('ref', 'oleObject', 'https://example.org/data.xlsx', true)),
    ]) {
        for (const chart of charts) expect(pres.parts.chartExternalData(chart)).toBeUndefined();
    }
});
it.each([
    ['', undefined],
    [rel('ref', 'image', 'payload.xml'), undefined],
    [rel('ref', 'image', 'https://example.org', true), undefined],
    [rel('ref', 'package', 'missing.xml'), '/missing.xml'],
])('关系错误在访问时报告图表或缺失目标路径 %#', (links, target) => {
    const { pres, charts } = sample(links);
    for (const chart of charts)
        expect(() => pres.parts.chartExternalData(chart)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CHART',
                path: target ?? chart.path,
            }),
        );
});
it('拒绝来自其他演示文稿的同路径实例', () => {
    const links = rel('ref', 'package', 'payload.xml');
    const { pres } = sample(links);
    for (const chart of sample(links).charts)
        expect(() => pres.parts.chartExternalData(chart)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: chart.path }),
        );
});
