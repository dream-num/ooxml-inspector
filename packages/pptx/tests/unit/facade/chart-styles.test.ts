import { DRAWINGML_MAIN_NS } from '@ooxml-inspector/drawingml';
import { strToU8 } from 'fflate';
import { expect, it } from 'vitest';
import { chartExRel, deck, frame, rel, rels } from './slide-deck.js';

const ns = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const refs =
    '<cs:lnRef idx="0"/><cs:fillRef idx="1"/><cs:effectRef idx="2"/><cs:fontRef idx="minor"/>';
const names =
    'axisTitle categoryAxis chartArea dataLabel dataPoint dataPoint3D dataPointLine dataPointMarker dataPointWireframe dataTable downBar dropLine errorBar floor gridlineMajor gridlineMinor hiLoLine leaderLine legend plotArea plotArea3D seriesAxis seriesLine title trendline trendlineLabel upBar valueAxis wall'.split(
        ' ',
    );
const entries = names.map((n) => `<cs:${n}>${refs}</cs:${n}>`).join('');
const style = strToU8(
    `<cs:chartStyle xmlns:cs="${ns}" id="12">${entries.replace('</cs:dataLabel>', '<cs:dataLabelCallout/></cs:dataLabel>')}</cs:chartStyle>`,
);
const palette = strToU8(
    `<cs:colorStyle xmlns:cs="${ns}" xmlns:a="${DRAWINGML_MAIN_NS}" meth="cycle"><a:schemeClr val="accent1"/></cs:colorStyle>`,
);
function link(kind: string, target: string, year = 2011, external = false) {
    return rel(
        kind + year,
        kind,
        target,
        external,
        `http://schemas.microsoft.com/office/${year}/relationships`,
    );
}
function example(a: string, ex = '', extraParts: Record<string, Uint8Array> = {}) {
    const pres = deck({
        objects: frame('a') + frame('cx', 'cx'),
        chartRel: chartExRel('cx', '../ex.xml'),
        extraParts: {
            '_rels/a.xml.rels': rels(a),
            '_rels/ex.xml.rels': rels(ex),
            'custom.xml': style,
            'colors.xml': palette,
            ...extraParts,
        },
    });
    const parts = pres.slideAt(0)?.parts;
    const chart = parts?.charts()[0];
    const extended = parts?.chartExs()[0];
    if (!chart || !extended) throw new Error('缺少图表');
    return { pres, chart, extended };
}
it.each([2011, 2012])('图表和 ChartEx 通过 %i 关系共享样式和配色，诊断按路径聚合', (year) => {
    const links =
        link('chartStyle', 'custom.xml', year) + link('chartColorStyle', 'colors.xml', year);
    const { pres, chart, extended } = example(links, links.replace('custom.xml', 'CUSTOM.XML'));
    expect(pres.diagnostics()).toEqual([]);
    const colors = pres.parts.chartColorStyle(extended);
    expect(colors?.meth).toBe('cycle');
    expect(pres.parts.chartColorStyle(chart)).toBe(colors);
    expect(pres.diagnostics()).toEqual([]);
    const value = pres.parts.chartStyle(chart);
    expect(value?.id).toBe(12);
    expect(pres.parts.chartStyle(extended)).toBe(value);
    expect(pres.parts.chartStyle(chart)).toBe(value);
    expect(pres.diagnostics()).toMatchObject([{ path: '/custom.xml', code: 'UNEXPECTED_ELEMENT' }]);
});
it.each(['chartStyle', 'chartColorStyle'] as const)(
    '%s 仅接受本演示文稿载入的图表，不猜测缺少的关系',
    (kind) => {
        const { pres, chart, extended } = example(link(kind, 'custom.xml', 2013));
        expect(pres.parts[kind](chart)).toBeUndefined();
        expect(pres.parts[kind](extended)).toBeUndefined();
        const foreign = example('');
        for (const item of [foreign.chart, foreign.extended, { ...chart }])
            expect(() => pres.parts[kind](item)).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART', path: item.path }),
            );
    },
);
for (const kind of ['chartStyle', 'chartColorStyle'] as const) {
    it.each([
        [link(kind, 'missing.xml'), '/missing.xml'],
        [link(kind, 'https://example.org', 2011, true), '/a.xml'],
        [link(kind, 'custom.xml') + link(kind, 'custom.xml', 2012), '/a.xml'],
        [link(kind, 'broken.xml'), '/broken.xml'],
    ])(`${kind} 在访问时拒绝缺失、外部、多重或损坏的目标 %#`, (links, path) => {
        const { pres, chart, extended } = example(links, '', { 'broken.xml': strToU8('<other/>') });
        expect(pres.parts[kind](extended)).toBeUndefined();
        for (let i = 0; i < 2; i++)
            expect(() => pres.parts[kind](chart)).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART', path }),
            );
        expect(pres.diagnostics()).toEqual([]);
    });
}
