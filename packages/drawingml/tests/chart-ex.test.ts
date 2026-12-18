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

describe('ChartEx 系列布局', () => {
    function layout(body: string) {
        const p = parse(
            wrap(
                data +
                    plot(
                        `<series layoutId="clusteredColumn"><layoutPr>${body}</layoutPr></series>`,
                    ),
            ),
        );
        return p.chart?.plotArea.plotAreaRegion.series[0]?.layoutPr;
    }
    it.each([
        ['binCount', '<binCount val="5"/>', 'val', 5],
        ['binCount', '<binCount>5</binCount>', 'text', 5],
        ['binSize', '<binSize val="2.5"/>', 'val', 2.5],
        ['binSize', '<binSize> 2.5E+0 </binSize>', 'text', 2.5],
    ] as const)('区分 %s 的 %s 声明', (key, body, source, value) => {
        expect(
            layout(`<binning intervalClosed="l" underflow="auto" overflow="30">${body}</binning>`)
                ?.binning,
        ).toMatchObject({
            intervalClosed: 'l',
            underflow: 'auto',
            overflow: 30,
            [key]: { value, source },
        });
    });
    it('区分空布局、空分箱、显式零值和未声明的属性', () => {
        expect(layout('')).toMatchObject({
            extLst: [],
            binning: undefined,
            aggregation: undefined,
        });
        expect(layout('<binning/>')?.binning).toEqual({
            intervalClosed: undefined,
            underflow: undefined,
            overflow: undefined,
            binSize: undefined,
            binCount: undefined,
        });
        expect(
            layout(
                '<binning underflow="0" overflow="auto"><binCount val="0"> </binCount></binning>',
            )?.binning,
        ).toMatchObject({ underflow: 0, overflow: 'auto', binCount: { source: 'val', value: 0 } });
        expect(layout('<visibility/><statistics/>')).toMatchObject({
            visibility: { meanMarker: undefined },
            statistics: { quartileMethod: undefined },
        });
    });
    it('只读当前命名空间下的布局声明，单独保留扩展', () => {
        const l =
            layout(`<v:aggregation xmlns:v="urn:vendor"/><binning><binSize>1.25</binSize></binning>
           <extLst><ext uri="custom"><v:binning xmlns:v="urn:vendor"/></ext></extLst>`);
        expect(l?.aggregation).toBeUndefined();
        expect(l?.binning?.binSize).toEqual({ source: 'text', value: 1.25 });
        expect(l?.extLst[0]?.uri).toBe('custom');
        expect(l?.extLst[0]?.node.child('binning', 'urn:vendor')).toBeDefined();
    });
    const geography =
        '<geography cultureLanguage="en" cultureRegion="US" attribution="fixture"><geoCache provider="fixture"><binary>AQ==</binary></geoCache></geography>';
    it('跳过地理配置子树后继续读取同级统计、小计与扩展', () => {
        const result = layout(
            `${geography}<statistics quartileMethod="inclusive"/><subtotals><idx val="1"/></subtotals><extLst><ext uri="custom"><v:item xmlns:v="urn:vendor"/></ext></extLst>`,
        );
        expect(result).toMatchObject({
            statistics: { quartileMethod: 'inclusive' },
            subtotals: [1],
            extLst: [{ type: 'unknown', uri: 'custom' }],
        });
    });
    it('保持空小计、缺失和显式假值的差异', () => {
        expect(layout('')?.subtotals).toBeUndefined();
        expect(layout('<subtotals/>')?.subtotals).toEqual([]);
        expect(
            layout(
                '<parentLabelLayout val="banner"/><regionLabelLayout val="showAll"/><visibility outliers="0" meanMarker="true"/><aggregation/><statistics quartileMethod="exclusive"/><subtotals><idx val="4"/><idx val="0"/></subtotals>',
            ),
        ).toMatchObject({
            parentLabelLayout: 'banner',
            regionLabelLayout: 'showAll',
            visibility: { outliers: false, meanMarker: true, meanLine: undefined },
            aggregation: true,
            binning: undefined,
            statistics: { quartileMethod: 'exclusive' },
            subtotals: [4, 0],
        });
    });
    it.each([
        `${geography}${geography}`,
        `<statistics/>${geography}`,
        '<aggregation/><binning/>',
        '<binning/><binning/>',
        '<aggregation/><visibility/>',
        '<binning><binCount val="5">5</binCount></binning>',
        '<binning><binCount val="4294967296"/></binning>',
        '<binning><binSize val="NaN"/></binning>',
        '<binning><binSize val="1e500"/></binning>',
        '<binning><binSize>3</binSize><binSize>3</binSize></binning>',
        '<subtotals><idx val="-1"/></subtotals>',
        '<regionLabelLayout val="banner"/>',
        '<extLst/><extLst/>',
        '<binning/><aggregation/>',
        '<binning><binCount>1</binCount><binSize>2</binSize></binning>',
        '<binning><binSize val="3">1</binSize></binning>',
        '<binning><binCount val="-1"/></binning>',
        '<binning><binCount>0.1</binCount></binning>',
        '<binning><binSize/></binning>',
        '<binning intervalClosed="left"/>',
        '<binning overflow="bad"/>',
        '<parentLabelLayout/>',
        '<statistics quartileMethod="other"/>',
        '<subtotals><idx/></subtotals>',
        '<visibility outliers="yes"/>',
    ])('拒绝非法布局 %s', (body) => {
        expect(() => layout(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/test.xml' }),
        );
    });
});

describe('ChartEx 数据标签', () => {
    function series(body: string) {
        const item = `<series layoutId="waterfall">${body}<dataId val="8"/><layoutPr><visibility connectorLines="1"/></layoutPr></series>`;
        return parse(wrap(data + plot(item))).chart?.plotArea.plotAreaRegion.series[0];
    }
    it('区分省略、空集合、空显示选项与空分隔符，跳过外部同名元素', () => {
        expect(series('<a:dataLabels/>')?.dataLabels).toBeUndefined();
        expect(series('<dataLabels/>')?.dataLabels).toMatchObject({
            pos: undefined,
            numFmt: undefined,
            visibility: undefined,
            separator: undefined,
            labels: [],
            hiddenIndices: [],
            extLst: [],
        });
        const labels = series(
            '<dataLabels><a:visibility/><visibility/><separator/><a:dataLabel/></dataLabels>',
        )?.dataLabels;
        expect(labels?.visibility).toStrictEqual({
            seriesName: undefined,
            categoryName: undefined,
            value: undefined,
        });
        expect(labels?.separator).toBe('');
        expect(labels?.labels).toEqual([]);
    });

    it('分开保留系列和单点格式、扩展与隐藏索引，后续布局仍正常读取', () => {
        const s = series(`<dataLabels pos="bestFit">
            <numFmt formatCode="0.00" sourceLinked="0"/>
            <spPr><a:noFill/></spPr>
            <txPr><a:bodyPr wrap="none"/><a:p/></txPr>
            <visibility seriesName="true" categoryName="false"/>
            <separator> &amp; &#10;</separator>
            <dataLabel idx="7" pos="inBase">
                <numFmt formatCode=""/><spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></spPr>
                <txPr><a:bodyPr wrap="square"/><a:p/></txPr>
                <visibility value="1"/><separator> / </separator>
                <extLst><ext uri="point"><a:x/></ext></extLst>
            </dataLabel>
            <dataLabel idx="0"/><dataLabel idx="7"/>
            <dataLabelHidden idx="4294967295"/><dataLabelHidden idx="7"/><dataLabelHidden idx="7"/>
            <extLst><ext><a:y/></ext></extLst>
        </dataLabels>`);
        expect(s).toMatchObject({ dataId: 8, layoutPr: { visibility: { connectorLines: true } } });
        const labels = s?.dataLabels;
        expect(labels).toMatchObject({
            pos: 'bestFit',
            numFmt: { formatCode: '0.00', sourceLinked: false },
            spPr: { fill: { type: 'noFill' } },
            txPr: { bodyPr: { wrap: 'none' } },
            visibility: { seriesName: true, categoryName: false, value: undefined },
            separator: ' & \n',
            hiddenIndices: [4294967295, 7, 7],
            extLst: [{ type: 'unknown', uri: undefined, node: { name: 'ext' } }],
        });
        expect(labels?.labels).toMatchObject([
            {
                idx: 7,
                pos: 'inBase',
                numFmt: { formatCode: '', sourceLinked: undefined },
                spPr: { fill: { type: 'solidFill' } },
                txPr: { bodyPr: { wrap: 'square' } },
                visibility: { seriesName: undefined, categoryName: undefined, value: true },
                separator: ' / ',
                extLst: [{ uri: 'point' }],
            },
            {
                idx: 0,
                pos: undefined,
                numFmt: undefined,
                separator: undefined,
                visibility: undefined,
            },
            { idx: 7, extLst: [] },
        ]);
    });

    it.each(['b', 'ctr', 'inBase', 'inEnd', 'l', 'outEnd', 'r', 't', 'bestFit'])(
        '保留位置 %s',
        (pos) => {
            const labels = series(
                `<dataLabels pos="${pos}"><dataLabel idx="1" pos="${pos}"/></dataLabels>`,
            )?.dataLabels;
            expect(labels?.pos).toBe(pos);
            expect(labels?.labels[0]?.pos).toBe(pos);
        },
    );

    it.each([
        '<dataLabels/><dataLabels/>',
        '<dataLabels pos=" ctr "/>',
        '<dataLabels pos="inside"/>',
        ...[
            '<numFmt/>',
            '<numFmt formatCode="0"><visibility/></numFmt>',
            '<dataLabel idx="1"><numFmt/></dataLabel>',
            '<numFmt formatCode="0" sourceLinked="yes"/>',
            '<visibility value="2"/>',
            '<visibility/><visibility/>',
            '<separator/><visibility/>',
            '<visibility><separator/></visibility>',
            '<txPr/>',
            '<dataLabel/>',
            '<dataLabel idx="1.0"/>',
            '<dataLabel idx="0" pos="bad"/>',
            '<dataLabel idx="1"><dataLabel idx="1"/></dataLabel>',
            '<dataLabel idx="1"><dataLabelHidden idx="1"/></dataLabel>',
            '<dataLabel idx="1"><visibility/><numFmt formatCode="0"/></dataLabel>',
            '<dataLabel idx="1"><visibility seriesName="bad"/></dataLabel>',
            '<dataLabelHidden/>',
            '<dataLabelHidden idx="-1"/>',
            '<dataLabelHidden idx="4294967296"/>',
            '<dataLabelHidden idx="0"><visibility/></dataLabelHidden>',
            '<dataLabelHidden idx="1"/><dataLabel idx="0"/>',
            '<extLst/><dataLabelHidden idx="1"/>',
            '<extLst/><extLst/>',
            '<other/>',
        ].map((item) => `<dataLabels>${item}</dataLabels>`),
    ])('拒绝非法数据标签 %#', (body) => {
        expect(() => series(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/test.xml' }),
        );
    });
});

describe('ChartEx 坐标轴', () => {
    function axis(body: string) {
        const axes = `<axis id="5"><valScaling min="0"/>${body}</axis><axis id="2"><catScaling/></axis>`;
        const result = parse(wrap(data + plot('', axes))).chart?.plotArea.axes;
        expect(result?.[1]).toMatchObject({ id: 2, catScaling: { gapWidth: undefined } });
        return result?.[0];
    }
    it('区分省略、空容器与显式关闭，忽略外部命名空间同名元素', () => {
        expect(axis('<a:title/><a:units/><a:tickLabels/>')).toMatchObject({
            title: undefined,
            units: undefined,
            majorGridlines: undefined,
            minorGridlines: undefined,
            majorTickMarks: undefined,
            minorTickMarks: undefined,
            tickLabels: undefined,
            numFmt: undefined,
            spPr: undefined,
            txPr: undefined,
        });
        expect(
            axis(
                '<title/><units/><majorGridlines/><majorTickMarks/><minorTickMarks type="none"/><tickLabels/><numFmt formatCode=""/>',
            ),
        ).toMatchObject({
            title: { tx: undefined, offset: undefined },
            units: { unit: undefined, unitsLabel: undefined, extLst: [] },
            majorGridlines: { spPr: undefined, extLst: [] },
            majorTickMarks: { type: undefined, extLst: [] },
            minorTickMarks: { type: 'none' },
            tickLabels: { extLst: [] },
            numFmt: { formatCode: '', sourceLinked: undefined },
        });
    });
    it('分别保留标题偏移、单位标签、两级网格和刻度、格式及每个节点的扩展', () => {
        const ext = (uri: string) => `<extLst><ext uri="${uri}"><a:entry/></ext></extLst>`;
        const line = '<spPr><a:ln w="12700"/></spPr>';
        const text = '<txPr><a:bodyPr wrap="none"/><a:p/></txPr>';
        const x =
            axis(`<title><tx><txData><f>AxisName</f><v>Title</v></txData></tx>${line}${text}<offset top="-1.25" left="2e-1"/>${ext('title')}</title>
        <units unit="millions"><unitsLabel><tx><rich><a:bodyPr/><a:p><a:r><a:t>USD</a:t></a:r></a:p></rich></tx>${line}${text}${ext('label')}</unitsLabel>${ext('units')}</units>
        <majorGridlines>${line}${ext('major')}</majorGridlines><minorGridlines>${ext('minor')}</minorGridlines>
        <majorTickMarks type="in">${ext('in')}</majorTickMarks><minorTickMarks type="cross">${ext('cross')}</minorTickMarks>
        <tickLabels>${ext('tick')}</tickLabels><numFmt formatCode="0.0%" sourceLinked="0"/>${line}${text}${ext('axis')}`);
        const spPr = { ln: { w: 12700 } };
        const txPr = { bodyPr: { wrap: 'none' } };
        expect(x).toMatchObject({
            id: 5,
            valScaling: { min: 0 },
            title: {
                tx: { txData: { f: { text: 'AxisName' }, v: 'Title' } },
                spPr,
                txPr,
                offset: { top: -1.25, left: 0.2 },
                extLst: [{ uri: 'title' }],
            },
            units: {
                unit: 'millions',
                unitsLabel: {
                    tx: { rich: { paragraphs: [{ runs: [{ t: 'USD' }] }] } },
                    spPr,
                    txPr,
                    extLst: [{ uri: 'label' }],
                },
                extLst: [{ uri: 'units' }],
            },
            majorGridlines: { spPr, extLst: [{ uri: 'major' }] },
            minorGridlines: { spPr: undefined, extLst: [{ uri: 'minor' }] },
            majorTickMarks: { type: 'in', extLst: [{ uri: 'in' }] },
            minorTickMarks: { type: 'cross', extLst: [{ uri: 'cross' }] },
            tickLabels: { extLst: [{ uri: 'tick', node: { name: 'ext' } }] },
            numFmt: { formatCode: '0.0%', sourceLinked: false },
            spPr,
            txPr,
            extLst: [{ uri: 'axis' }],
        });
    });
    it.each([
        'hundreds',
        'thousands',
        'tenThousands',
        'hundredThousands',
        'millions',
        'tenMillions',
        'hundredMillions',
        'billions',
        'trillions',
        'percentage',
    ])('读取单位 %s', (unit) => {
        expect(axis(`<units unit="${unit}"/>`)?.units?.unit).toBe(unit);
    });
    it.each([
        '<title><offset top="0"/></title>',
        '<title><offset left="0"/></title>',
        '<title><offset top="INF" left="0"/></title>',
        '<title><tx/></title>',
        '<title><txPr/><spPr/></title>',
        '<title><offset top="0" left="0"><extLst/></offset></title>',
        '<units unit="thousand"/>',
        '<units unit=" percentage "/>',
        '<units><unitsLabel/><unitsLabel/></units>',
        '<units><unitsLabel><offset top="1" left="2"/></unitsLabel></units>',
        '<units><extLst/><unitsLabel/></units>',
        '<majorGridlines><spPr/><spPr/></majorGridlines>',
        '<minorGridlines><spPr><a:ln w="-1"/></spPr></minorGridlines>',
        '<majorTickMarks type="inside"/>',
        '<minorTickMarks type=" out "/>',
        '<majorTickMarks><spPr/></majorTickMarks>',
        '<tickLabels><txPr/></tickLabels>',
        '<tickLabels><extLst/><extLst/></tickLabels>',
        '<numFmt/>',
        '<numFmt formatCode="0" sourceLinked="bad"/>',
        '<numFmt formatCode="0"><tickLabels/></numFmt>',
        '<txPr/>',
    ])('拒绝非法轴声明 %#', (body) => {
        expect(() => axis(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/test.xml' }),
        );
    });
});

describe('ChartEx 图表与单点格式', () => {
    const line = (w: number) => `<spPr><a:ln w="${w}"/></spPr>`;
    const item = (body: string) => `<series layoutId="waterfall">${body}</series>`;
    const text = '<txPr><a:bodyPr wrap="square"/><a:p><a:r><a:t>x</a:t></a:r></a:p><a:p/></txPr>';
    const badLine = line(-1);

    it('分别读取图表区、标题及图例的格式，保留文本属性中的原始段落', () => {
        const p = parse(
            wrap(`${data}<chart>
            <title><tx><txData><v>Q1</v></txData></tx>${line(1)}${text}<offset top="0" left="2"/></title>
            <plotArea><plotAreaRegion/></plotArea>
            <legend>${line(2)}<txPr><a:bodyPr wrap="none"/><a:p/></txPr></legend>
          </chart>${line(3)}${text}`),
        );
        expect(p.spPr?.ln?.w).toBe(3);
        expect(p.txPr?.paragraphs).toHaveLength(2);
        expect(p.chart?.title).toMatchObject({
            tx: { txData: { v: 'Q1' } },
            spPr: { ln: { w: 1 } },
            offset: { top: 0, left: 2 },
            txPr: {
                bodyPr: { wrap: 'square' },
                paragraphs: [{ runs: [{ type: 'r', t: 'x' }] }, { runs: [] }],
            },
        });
        expect(p.chart?.legend).toMatchObject({
            spPr: { ln: { w: 2 } },
            txPr: { bodyPr: { wrap: 'none' } },
        });
    });

    it('仪表板分支同样保留 chartSpace 的形状和文本属性', () => {
        const p = parse(
            wrap(
                `${data}<dashboard entrypoint="home"><bindings><binding id="0" name="v" type="val"/></bindings><artifacts><artifact type="html" name="home"/></artifacts></dashboard>${line(4)}${text}`,
            ),
        );
        expect(p.chart).toBeUndefined();
        expect(p.spPr?.ln?.w).toBe(4);
        expect(p.txPr?.bodyPr.wrap).toBe('square');
    });

    it('区分绘图区和绘图表面，分别保留扩展', () => {
        const ext = (uri: string) => `<extLst><ext uri="${uri}"><a:x/></ext></extLst>`;
        const area = parse(
            wrap(
                data +
                    plot(
                        `<plotSurface>${line(1)}${ext('surface')}</plotSurface>${item('')}${ext('region')}`,
                        `<axis id="0"><valScaling/></axis>${line(2)}${ext('area')}`,
                    ),
            ),
        ).chart?.plotArea;
        expect(area).toMatchObject({
            spPr: { ln: { w: 2 } },
            extLst: [{ uri: 'area' }],
            axes: [{ id: 0 }],
            plotAreaRegion: {
                plotSurface: { spPr: { ln: { w: 1 } }, extLst: [{ uri: 'surface' }] },
                extLst: [{ uri: 'region' }],
                series: [{ dataPts: [] }],
            },
        });
    });

    it('数据点按文件顺序保留重复与稀疏索引，系列、数据点和标签的格式独立', () => {
        const region = parse(
            wrap(
                data +
                    plot(
                        item(`${line(1)}
            <dataPt idx="4294967295">${line(2)}<extLst><ext><a:x/></ext></extLst></dataPt>
            <dataPt idx="0"/><dataPt idx="0"><spPr><a:noFill/></spPr></dataPt>
            <dataLabels><dataLabel idx="0">${line(3)}</dataLabel></dataLabels><dataId val="1"/>`) +
                            item(''),
                    ),
            ),
        ).chart?.plotArea.plotAreaRegion;
        expect(region?.series).toMatchObject([
            {
                spPr: { ln: { w: 1 } },
                dataPts: [
                    { idx: 4294967295, spPr: { ln: { w: 2 } }, extLst: [{ uri: undefined }] },
                    { idx: 0, spPr: undefined, extLst: [] },
                    { idx: 0, spPr: { fill: { type: 'noFill' } } },
                ],
                dataLabels: { labels: [{ idx: 0, spPr: { ln: { w: 3 } } }] },
                dataId: 1,
            },
            { spPr: undefined, dataPts: [] },
        ]);
        expect(
            region?.series[0]?.dataPts[0]?.extLst[0]?.node.child('x', DRAWINGML_MAIN_NS),
        ).toBeDefined();
    });

    it('区分省略与空声明，跳过外部命名空间的同名元素', () => {
        const p = parse(
            wrap(`${data + plot(`<a:plotSurface/>${item('<a:spPr/><a:dataPt/>')}`)}<a:txPr/>`),
        );
        expect(p).toMatchObject({
            spPr: undefined,
            txPr: undefined,
            chart: {
                plotArea: {
                    spPr: undefined,
                    plotAreaRegion: {
                        plotSurface: undefined,
                        series: [{ spPr: undefined, dataPts: [] }],
                    },
                },
            },
        });
        const region = parse(
            wrap(data + plot(`<plotSurface/>${item('<dataPt idx="7"><spPr/></dataPt>')}`)),
        ).chart?.plotArea.plotAreaRegion;
        expect(region?.plotSurface).toStrictEqual({ spPr: undefined, extLst: [] });
        expect(region?.series[0]?.dataPts[0]?.spPr).toBeDefined();
    });

    it.each([
        plot() + badLine,
        `${plot()}<txPr/>`,
        `<chart><title>${badLine}</title><plotArea><plotAreaRegion/></plotArea></chart>`,
        '<chart><title><txPr/></title><plotArea><plotAreaRegion/></plotArea></chart>',
        `<chart><plotArea><plotAreaRegion/></plotArea><legend>${badLine}</legend></chart>`,
        '<chart><plotArea><plotAreaRegion/></plotArea><legend><txPr/></legend></chart>',
        plot('', badLine),
        plot(`<plotSurface>${badLine}</plotSurface>`),
        plot('<plotSurface><spPr/><spPr/></plotSurface>'),
        plot('<plotSurface><extLst/><spPr/></plotSurface>'),
        plot('<plotSurface><txPr/></plotSurface>'),
        plot(item(badLine)),
        ...[
            '<dataPt/>',
            '<dataPt idx="-1"/>',
            '<dataPt idx="1.5"/>',
            '<dataPt idx="4294967296"/>',
            ...[badLine, '<txPr/>', '<spPr/><spPr/>', '<extLst/><extLst/>', '<extLst/><spPr/>'].map(
                (x) => `<dataPt idx="1">${x}</dataPt>`,
            ),
        ].map((x) => plot(item(x))),
    ])('拒绝非法格式声明 %#', (body) => {
        expect(() => parse(wrap(data + body))).toThrowError(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/test.xml' }),
        );
    });
});
