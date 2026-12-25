import { openPackage } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, parseChartStylePart } from '../src/index.js';

const ns = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const names = [
    'axisTitle',
    'categoryAxis',
    'chartArea',
    'dataLabel',
    'dataPoint',
    'dataPoint3D',
    'dataPointLine',
    'dataPointMarker',
    'dataPointWireframe',
    'dataTable',
    'downBar',
    'dropLine',
    'errorBar',
    'floor',
    'gridlineMajor',
    'gridlineMinor',
    'hiLoLine',
    'leaderLine',
    'legend',
    'plotArea',
    'plotArea3D',
    'seriesAxis',
    'seriesLine',
    'title',
    'trendline',
    'trendlineLabel',
    'upBar',
    'valueAxis',
    'wall',
];
const line = '<cs:lnRef idx="0"/>';
const refs = `${line}<cs:fillRef idx="1"/><cs:effectRef idx="2"/><cs:fontRef idx="minor"/>`;
const entry = (name: string) => `<cs:${name}>${refs}</cs:${name}>`;
const body = names.map(entry).join('');
const wrap = (content = body, attrs = '') =>
    `<cs:chartStyle xmlns:cs="${ns}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:f="urn:test" ${attrs}>${content}</cs:chartStyle>`;
function parse(xml: string) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/vnd.ms-office.chartstyle+xml"/></Types>',
            ),
            'style.xml': strToU8(xml),
        }),
    ).part('/style.xml');
    if (!part) throw new Error('缺少图表样式部件');
    return parseChartStylePart(part);
}

describe('图表样式', () => {
    it('仅要求必填条目，不补默认值或按主题展开引用', () => {
        const p = parse(wrap(`<f:title/>${body}`));
        expect(p.diagnostics).toStrictEqual([]);
        expect(p.path).toBe('/style.xml');
        expect(p.rawPart.path).toBe(p.path);
        expect(p.xmlDocument()).toBe(p.xmlDocument());
        expect(p).toMatchObject({
            id: undefined,
            dataLabelCallout: undefined,
            dataPointMarkerLayout: undefined,
            extLst: [],
            wall: {
                lnRef: { idx: 0, mods: undefined },
                lineWidthScale: undefined,
                fillRef: { idx: 1 },
                effectRef: { idx: 2 },
                fontRef: { idx: 'minor' },
            },
        });
    });
    it('区分颜色、样式色和覆盖声明，保留修饰符顺序与两级扩展', () => {
        const ext = '<cs:extLst><a:ext uri="custom"><f:item/></a:ext></cs:extLst>';
        const first = `<cs:axisTitle mods="  future  future allowNoFillOverride ">
      <cs:lnRef idx="4294967295" mods=""><a:schemeClr val="accent2"/><cs:styleClr val="001"><a:lumMod val="65000"/><a:inv/></cs:styleClr></cs:lnRef>
      <cs:lineWidthScale> 2e-1 </cs:lineWidthScale><cs:fillRef idx="0"><cs:styleClr/></cs:fillRef>
      <cs:effectRef idx="2"><cs:styleClr val=""/></cs:effectRef>
      <cs:fontRef idx="major" mods="ignoreCSTransforms"><cs:styleClr val="future"/></cs:fontRef>
      <cs:spPr><a:noFill/></cs:spPr><cs:defRPr b="1"><a:latin typeface="Test"/></cs:defRPr><cs:bodyPr wrap="none"/>${ext}</cs:axisTitle>`;
        const p = parse(wrap(body.replace(entry('axisTitle'), first) + ext, 'id="+00"'));
        expect(p.id).toBe(0);
        expect(p.axisTitle).toMatchObject({
            mods: ['future', 'future', 'allowNoFillOverride'],
            lnRef: {
                idx: 4294967295,
                mods: [],
                color: { type: 'schemeClr', val: 'accent2' },
                styleClr: {
                    val: '001',
                    transforms: [{ type: 'lumMod', val: 65000 }, { type: 'inv' }],
                },
            },
            lineWidthScale: 0.2,
            fillRef: { styleClr: { val: undefined } },
            effectRef: { styleClr: { val: '' } },
            fontRef: { idx: 'major', mods: ['ignoreCSTransforms'], styleClr: { val: 'future' } },
            spPr: { fill: { type: 'noFill' } },
            defRPr: { b: true, latin: { typeface: 'Test' } },
            bodyPr: { wrap: 'none' },
        });
        for (const list of [p.extLst, p.axisTitle.extLst])
            expect(list).toMatchObject([{ type: 'unknown', uri: 'custom', node: { name: 'ext' } }]);
    });
    it('分类轴的 spPr 晚于 defRPr 时保留两项声明并报告乱序', () => {
        const tail = '<cs:defRPr sz="900"/><cs:spPr><a:noFill/></cs:spPr>';
        const p = parse(wrap(body.replace('</cs:categoryAxis>', `${tail}</cs:categoryAxis>`)));
        expect(p.categoryAxis).toMatchObject({
            defRPr: { sz: 900 },
            spPr: { fill: { type: 'noFill' } },
        });
        expect(p.xmlDocument().root.child('categoryAxis', ns)?.rawStr()).toContain(tail);
        expect(p.diagnostics).toStrictEqual([
            {
                path: p.path,
                code: 'OUT_OF_ORDER_ELEMENT',
                element: 'spPr',
                message: 'Out-of-order <cs:spPr> in <cs:categoryAxis>',
            },
        ]);
    });

    it('按出现顺序逐项报告乱序的可选字段并保留声明', () => {
        const tail = '<cs:defRPr sz="900"/><cs:spPr/><cs:lineWidthScale>2</cs:lineWidthScale>';
        const p = parse(wrap(body.replace(refs, refs + tail)));
        expect(p.axisTitle).toMatchObject({ defRPr: { sz: 900 }, spPr: {}, lineWidthScale: 2 });
        expect(p.diagnostics.map(({ code, element }) => [code, element])).toEqual([
            ['OUT_OF_ORDER_ELEMENT', 'spPr'],
            ['OUT_OF_ORDER_ELEMENT', 'lineWidthScale'],
        ]);
    });

    it.each([
        ['dataLabel', 'dataLabelCallout', entry('dataLabelCallout')],
        ['dataPointMarker', 'dataPointMarkerLayout', '<cs:dataPointMarkerLayout size="5"/>'],
    ] as const)('在 %s 内跳过 %s 子树并保留原文', (parent, element, xml) => {
        const end = `</cs:${parent}>`;
        const p = parse(wrap(body.replace(end, xml + end)));
        expect(p[element]).toBeUndefined();
        expect(p.xmlDocument().root.child(parent, ns)?.child(element, ns)?.rawStr()).toBe(xml);
        expect(p.diagnostics).toStrictEqual([
            {
                path: p.path,
                code: 'UNEXPECTED_ELEMENT',
                element,
                message: `Unexpected <cs:${element}> in <cs:${parent}>`,
            },
        ]);
    });

    it.each([2, 72])('保留标记大小 %i 和显式空的线宽倍率', (size) => {
        const p = parse(
            wrap(
                body
                    .replace(line, `${line}<cs:lineWidthScale/>`)
                    .replace(
                        entry('dataPointWireframe'),
                        `<cs:dataPointMarkerLayout symbol=" x " size="${size}"/>${entry('dataPointWireframe')}`,
                    ),
            ),
        );
        expect(p.dataPointMarkerLayout).toEqual({ symbol: 'x', size });
        expect(p.axisTitle.lineWidthScale).toBe('');
    });
    it.each([
        wrap().replace(ns, 'other'),
        wrap().replaceAll('chartStyle', 'colorStyle'),
        wrap(body, 'id="-1"'),
        wrap(body.replace(entry('wall'), '')),
        wrap(entry('axisTitle') + body),
        wrap(entry('wall') + body.replace(entry('wall'), '')),
        wrap(`${body}<cs:other/>`),
        wrap(`${body}<cs:extLst><a:ext/></cs:extLst>`),
        ...['size="1"', 'size="73"', 'symbol="auto"'].map((attrs) =>
            wrap(
                body.replace(
                    entry('dataPointMarker'),
                    `${entry('dataPointMarker')}<cs:dataPointMarkerLayout ${attrs}/>`,
                ),
            ),
        ),
        ...[
            '',
            line + line,
            '<cs:lnRef/>',
            '<cs:lnRef idx="4294967296"/>',
            `${line}<cs:lineWidthScale>NaN</cs:lineWidthScale>`,
            `${line}<cs:lineWidthScale> </cs:lineWidthScale>`,
            ...[
                '<a:schemeClr val="tx1"/><a:srgbClr val="123456"/>',
                '<cs:styleClr/><cs:styleClr/>',
                '<cs:styleClr/><a:schemeClr val="tx1"/>',
                '<cs:styleClr><a:lumMod/></cs:styleClr>',
                '<cs:schemeClr val="tx1"/>',
            ].map((v) => `<cs:lnRef idx="1">${v}</cs:lnRef>`),
        ].map((v) => wrap(body.replace(line, v))),
        wrap(body.replace('minor', 'auto')),
        wrap(
            body.replace(
                refs,
                refs.replace(line, '').replace('<cs:effectRef', `${line}<cs:effectRef`),
            ),
        ),
        wrap(body.replace(refs, `<cs:spPr/>${refs}`)),
        wrap(body.replace(refs, `${refs}<cs:bogus/>`)),
        wrap(body.replace(refs, `${refs}<cs:defRPr sz="1"/>`)),
        wrap(body.replace(refs, `${refs}<cs:spPr/><cs:bodyPr/><cs:spPr/>`)),
        wrap(body.replace(refs, `${refs}<a:spPr/>`)),
        wrap(body.replace(entry('dataLabel'), entry('dataLabelCallout') + entry('dataLabel'))),
        wrap(body.replace(refs, `${refs}<cs:extLst><cs:ext uri="a"/></cs:extLst>`)),
    ])('拒绝非法结构或词法 %#', (xml) =>
        expect(() => parse(xml)).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/style.xml' }),
        ),
    );
    it('透传 XML 错误', () =>
        expect(() => parse(wrap().replace('</cs:chartStyle>', ''))).toThrow(XmlError));
});

it.each(['dataPoint', 'dataPoint3D'] as const)('保留 %s 内阴影的占位色', (name) => {
    const tail =
        '<cs:spPr><a:effectLst><a:innerShdw><a:schemeClr val="phClr"/></a:innerShdw></a:effectLst></cs:spPr>';
    const end = `</cs:${name}>`;
    const p = parse(wrap(body.replace(end, tail + end)));
    expect(p[name].spPr?.effectLst?.innerShdw).toMatchObject({
        blurRad: undefined,
        dist: undefined,
        dir: undefined,
        color: { type: 'schemeClr', val: 'phClr' },
    });
});
