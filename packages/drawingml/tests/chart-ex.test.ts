import { openPackage } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
    DRAWINGML_CHART_EX_NS,
    DRAWINGML_MAIN_NS,
    DrawingMlError,
    parseChartExPart,
} from '../src/index.js';

const ns = DRAWINGML_CHART_EX_NS;
const dim = '<numDim type="val"><f>Sales</f></numDim>';
const data = `<chartData><data id="0">${dim}</data></chartData>`;
const plot = (series = '', axes = '') =>
    `<chart><plotArea><plotAreaRegion>${series}</plotAreaRegion>${axes}</plotArea></chart>`;
const wrap = (body: string, attrs = '') =>
    `<chartSpace xmlns="${ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="${DRAWINGML_MAIN_NS}" ${attrs}>${body}</chartSpace>`;
function parse(xml: string) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/vnd.ms-office.chartex+xml"/></Types>',
            ),
            'test.xml': strToU8(xml),
        }),
    ).part('/test.xml');
    if (!part) throw new Error('未找到图表');
    return parseChartExPart(part);
}
describe('ChartEx 部件', () => {
    it('保留维度顺序、方向、层级、稀疏点和外部数据声明', () => {
        const p = parse(
            wrap(
                `<chartData><externalData r:id="data" autoUpdate="0"/><data id="7">
        <strDim type="cat"><f dir="row"> Sales </f><nf dir="col">Labels</nf>
        <lvl ptCount="4" name="region"><pt idx="2">  Q3 </pt><pt idx="3"/></lvl><lvl ptCount="0"/></strDim>
        <numDim type="size"><lvl ptCount="2000000000" formatCode="0.00"><pt idx="1">-2.5E+2</pt><pt idx="12345">.3</pt></lvl></numDim>
        <f:data xmlns:f="urn:alien"/><strDim type="colorStr"><f>Colors</f></strDim></data><data id="0">${dim}</data></chartData>${plot()}`,
                'version="0.0" featureList="" fallbackImg="img"',
            ),
        );
        expect(p).toMatchObject({
            path: '/test.xml',
            version: '0.0',
            featureList: '',
            fallbackImg: 'img',
            dashboard: undefined,
            chartData: {
                externalData: { rId: 'data', autoUpdate: false },
                data: [
                    {
                        id: 7,
                        dimensions: [
                            {
                                kind: 'strDim',
                                type: 'cat',
                                f: { dir: 'row', text: ' Sales ' },
                                nf: { dir: 'col', text: 'Labels' },
                                levels: [
                                    {
                                        ptCount: 4,
                                        name: 'region',
                                        points: [
                                            { idx: 2, value: '  Q3 ' },
                                            { idx: 3, value: '' },
                                        ],
                                    },
                                    { ptCount: 0, points: [] },
                                ],
                            },
                            {
                                kind: 'numDim',
                                type: 'size',
                                f: undefined,
                                levels: [
                                    {
                                        formatCode: '0.00',
                                        ptCount: 2000000000,
                                        points: [
                                            { idx: 1, value: -250 },
                                            { idx: 12345, value: 0.3 },
                                        ],
                                    },
                                ],
                            },
                            { type: 'colorStr', f: { dir: undefined } },
                        ],
                    },
                    { id: 0 },
                ],
            },
        });
        expect(p.xmlDocument()).toBe(p.xmlDocument());
    });
    it('保留标题富文本、系列名称、轴引用和显式默认值', () => {
        const series =
            '<series layoutId="paretoLine" ownerIdx="0" hidden="false" formatIdx="1" uniqueId="a"><tx><txData><v/></txData></tx><dataId val="8"/><axisId>2</axisId><axisId>0</axisId></series><series layoutId="boxWhisker"/>';
        const axes =
            '<axis id="2" hidden="1"><valScaling min="auto" max="5" majorUnit="1"/></axis><axis id="0"><catScaling gapWidth="auto"/></axis>';
        const chart = plot(series, axes).replace(
            '<chart>',
            '<chart><title><tx><rich><a:bodyPr/><a:p><a:r><a:t>hi</a:t></a:r></a:p></rich></tx></title>',
        );
        const p = parse(wrap(data + chart));
        expect(p.version).toBeUndefined();
        expect(p.chart?.title?.tx).toHaveProperty('rich');
        expect(p.chart?.plotArea).toMatchObject({
            plotAreaRegion: {
                series: [
                    {
                        layoutId: 'paretoLine',
                        ownerIdx: 0,
                        hidden: false,
                        formatIdx: 1,
                        uniqueId: 'a',
                        tx: { txData: { v: '' } },
                        dataId: 8,
                        axisIds: [
                            { source: 'text', value: 2 },
                            { source: 'text', value: 0 },
                        ],
                    },
                    { layoutId: 'boxWhisker', hidden: undefined, dataId: undefined, axisIds: [] },
                ],
            },
            axes: [
                { id: 2, hidden: true, valScaling: { min: 'auto', max: 5, majorUnit: 1 } },
                { id: 0, catScaling: { gapWidth: 'auto' } },
            ],
        });
    });
    it('轴引用保留属性与文本写法、顺序和重复项，不检查引用目标', () => {
        const p = parse(
            wrap(
                data +
                    plot(
                        '<series layoutId="paretoLine"><axisId val="2"/><axisId> 2 </axisId><axisId val="0"> </axisId></series>',
                    ),
            ),
        );
        expect(p.chart?.plotArea.plotAreaRegion.series[0]?.axisIds).toEqual([
            { source: 'val', value: 2 },
            { source: 'text', value: 2 },
            { source: 'val', value: 0 },
        ]);
    });
    it('仪表板资源只保留文本', () => {
        const p = parse(
            wrap(
                `${data}<dashboard entrypoint="home"><bindings><binding id="0" name="v" type="val"/></bindings><artifacts><artifact type="html" name="home">&lt;p&gt;A&lt;/p&gt;</artifact></artifacts></dashboard>`,
            ),
        );
        expect(p.chart).toBeUndefined();
        expect(p.dashboard).toEqual({
            entrypoint: 'home',
            extLst: [],
            bindings: { items: [{ id: 0, name: 'v', type: 'val' }], extLst: [] },
            artifacts: { items: [{ type: 'html', name: 'home', text: '<p>A</p>' }], extLst: [] },
        });
    });
    it('保留各级扩展与显式偏移，不串用相邻容器的扩展', () => {
        const ext = (uri: string) =>
            `<extLst><ext uri="${uri}"><v:item xmlns:v="urn:vendor"/></ext></extLst>`;
        const p = parse(
            wrap(`<chartData><data id="1">${dim}${ext('d')}</data>${ext('data')}</chartData>
            <chart><title><offset top="1" left="-0.5"/>${ext('title')}</title>
            <plotArea><plotAreaRegion><series layoutId="funnel">${ext('series')}</series>${ext('region')}</plotAreaRegion>
            <axis id="1"><valScaling/>${ext('axis')}</axis>${ext('plot')}</plotArea>
            <legend>${ext('legend')}</legend>${ext('chart')}</chart>${ext('root')}`),
        );
        const chart = p.chart;
        const area = chart?.plotArea;
        expect(
            [
                p,
                p.chartData,
                p.chartData.data[0],
                chart,
                chart?.title,
                chart?.legend,
                area,
                area?.plotAreaRegion,
                area?.plotAreaRegion.series[0],
                area?.axes[0],
            ].map((o) => o?.extLst[0]?.uri),
        ).toEqual([
            'root',
            'data',
            'd',
            'chart',
            'title',
            'legend',
            'plot',
            'region',
            'series',
            'axis',
        ]);
        expect(chart?.title?.offset).toEqual({ top: 1, left: -0.5 });
        expect(p.extLst[0]?.node.child('item', 'urn:vendor')).toBeDefined();
        expect(p.xmlDocument()).toBe(p.xmlDocument());
    });
    it('XML 语法错误原样透出', () => {
        expect(() => parse('<')).toThrowError(XmlError);
    });
    it.each([
        wrap(`${data}${plot()}<extLst><x/></extLst>`),
        wrap(
            `<chartData><data id="1">${dim}</data><data id="01">${dim}</data></chartData>${plot()}`,
        ),
        wrap(`${data}${plot()}<extLst/><extLst/>`),
        wrap(data + plot().replace('</chart>', '<legend><offset left="1"/></legend></chart>')),
        wrap(data + plot().replace('</chart>', '<legend><tx/></legend></chart>')),

        '<chartSpace/>',
        wrap(plot()),
        wrap(data),
        wrap(data + plot() + plot()),
        wrap(data + data + plot()),
        wrap(`${data}<chart/>`),
        wrap(`${data}<chart><plotArea/></chart>`),
        wrap(`<chartData/>${plot()}`),
        wrap(data.replace(dim, '') + plot()),
        wrap(data.replace('id="0"', 'id="4294967296"') + plot()),
        wrap(data.replace('<data ', '<externalData id="x"/><data ') + plot()),
        wrap(`${data}<dashboard entrypoint="a"><bindings/><artifacts/></dashboard>`),
        ...[
            '<numDim type="val"/>',
            '<numDim type="cat"><f/></numDim>',
            '<strDim type="cat"><nf/></strDim>',
            '<numDim type="val"><f dir="bad"/></numDim>',
            '<numDim type="val"><lvl/></numDim>',
            '<numDim type="val"><lvl ptCount="1"><pt>5</pt></lvl></numDim>',
            '<numDim type="val"><lvl ptCount="1"><pt idx="0">0x10</pt></lvl></numDim>',
            '<numDim type="val"><lvl ptCount="1"/><f/></numDim>',
        ].map((s) => wrap(data.replace(dim, s) + plot())),
        ...[
            '<series/>',
            '<series layoutId="histogram"/>',
            '<series layoutId="funnel" hidden="on"/>',
            '<series layoutId="funnel"><tx><txData/></tx></series>',
            '<series layoutId="paretoLine"><axisId val="2">2</axisId></series>',
            '<series layoutId="paretoLine"><axisId val="4294967296"/></series>',
            '<series layoutId="paretoLine"><axisId val=""/></series>',
            '<series layoutId="paretoLine"><axisId/></series>',
            '<series layoutId="treemap"><axisId>-1</axisId></series>',
            '<series layoutId="regionMap"><dataId val="1"/><dataId val="2"/></series>',
        ].map((s) => wrap(data + plot(s))),
        ...[
            '<axis id="0"/>',
            '<axis id="0"><catScaling/><valScaling/></axis>',
            '<axis id="0"><catScaling gapWidth="-1"/></axis>',
            '<axis id="0"><valScaling minorUnit="0"/></axis>',
        ].map((s) => wrap(data + plot('', s))),
    ])('结构或字段错误保留部件路径 %#', (xml) => {
        expect(() => parse(xml)).toThrowError(DrawingMlError);
        expect(() => parse(xml)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/test.xml' }),
        );
    });
});
