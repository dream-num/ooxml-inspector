import { DRAWINGML_CHART_NS, DRAWINGML_CHART_STRICT_NS } from '@ooxml-inspector/drawingml';
import { strToU8 } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { chartExRel, deck, frame, rel, rels } from './slide-deck.js';

function sample(links: string, declared = true, strict = false, xml?: string) {
    const ns = strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS;
    const chart = strToU8(
        `<c:chartSpace xmlns:c="${ns}" xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart>${declared ? '<c:userShapes r:id="drawing"/>' : ''}</c:chartSpace>`,
    );
    const pres = deck({
        objects: frame('otherChart') + frame('b') + frame('cx', 'cx'),
        chartRel:
            rel('otherChart', 'chart', '../other.xml') +
            rel('b', 'chart', '../b.xml') +
            chartExRel('cx', '../ex.xml'),
        chartB: chart,
        extraParts: {
            'other.xml': chart,
            '_rels/other.xml.rels': rels(links),
            '_rels/b.xml.rels': rels(rel('drawing', 'chartUserShapes', 'TARGET.XML')),
            'target.xml': strToU8(xml ?? `<c:userShapes xmlns:c="${ns}"/>`),
        },
    });
    const slide = pres.slideAt(0);
    const [a, b] = slide?.parts.charts() ?? [];
    const ex = slide?.parts.chartExs()[0];
    if (!a || !b || !ex) throw new Error('图表缺失');
    return { pres, a, b, ex };
}

it.each([true, false])('沿显式关系读取并跨图表复用目标，Strict=%s', (strict) => {
    const { pres, a, b } = sample(
        rel('unused', 'chartUserShapes', 'missing.xml') +
            rel(
                'drawing',
                'chartUserShapes',
                'target.xml',
                false,
                strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS,
            ),
        true,
        strict,
    );
    const drawing = pres.parts.chartDrawing(a);
    expect(drawing).toMatchObject({ path: '/target.xml', anchors: [] });
    expect(pres.parts.chartDrawing(b)).toBe(drawing);
    expect(pres.parts.chartDrawing(a)).toBe(drawing);
});
it('未声明时不扫描关系，拒绝副本、其他演示文稿与扩展图表', () => {
    const { pres, a, ex } = sample(rel('drawing', 'chartUserShapes', 'missing.xml'), false);
    expect(pres.parts.chartDrawing(a)).toBeUndefined();
    for (const item of [{ ...a }, sample('').a, ex]) {
        // @ts-expect-error 扩展图表不能作为普通图表传入
        expect(() => pres.parts.chartDrawing(item)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: item.path }),
        );
    }
});
it.each([
    ['', '/other.xml'],
    [rel('drawing', 'image', 'target.xml'), '/other.xml'],
    [rel('drawing', 'chartUserShapes', 'https://example.org/target.xml', true), '/other.xml'],
    [rel('drawing', 'chartUserShapes', 'missing.xml'), '/missing.xml'],
    [rel('drawing', 'chartUserShapes', 'target.xml'), '/target.xml'],
])('仅在访问时报告关系或目标错误 %#', (links, path) => {
    const { pres, a } = sample(links, true, false, '<wrong/>');
    for (let i = 0; i < 2; i++)
        expect(() => pres.parts.chartDrawing(a)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path }),
        );
});
