import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
    drawingTextBodyToPlainText,
    parseChartPart,
} from '../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_REL_STRICT_NS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

function parseChartXml(xml: string) {
    const pkg = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            ),
            '_rels/.rels': strToU8(`<Relationships xmlns="${REL_NS}"/>`),
            'xl/charts/chart1.xml': strToU8(xml),
        }),
    );
    const part = pkg.part('/xl/charts/chart1.xml');
    if (part === undefined) {
        throw new Error('chart1.xml missing');
    }
    return parseChartPart(part);
}

function expectChartError(xml: string): void {
    expect(() => parseChartXml(xml)).toThrow(DrawingMlError);
    try {
        parseChartXml(xml);
    } catch (err) {
        expect(err).toBeInstanceOf(DrawingMlError);
        expect((err as DrawingMlError).code).toBe('INVALID_CHART');
    }
}

describe('parseChartPart', () => {
    it('parses Transitional combo bar+line chart with title, legend, dLbls, trendline, errBars, axes, view3D, printSettings', () => {
        const chartPart = parseChartXml(`<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}">
  <c:date1904 val="0"/>
  <c:lang val="en-US"/>
  <c:roundedCorners val="0"/>
  <c:style val="12"/>
  <c:clrMapOvr bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <c:pivotSource><c:name>Sheet1!PivotTable1</c:name><c:fmtId val="1"/></c:pivotSource>
  <c:protection><c:chartObject val="1"/><c:data val="0"/></c:protection>
  <c:chart>
    <c:title>
      <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Combo Chart</a:t></a:r></a:p></c:rich></c:tx>
      <c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:x val="0.1"/><c:y val="0.05"/></c:manualLayout></c:layout>
      <c:overlay val="0"/>
    </c:title>
    <c:autoTitleDeleted val="0"/>
    <c:view3D><c:rotX val="15"/><c:hPercent val="100"/><c:rotY val="20"/><c:depthPercent val="100"/><c:rAngAx val="1"/><c:perspective val="30"/></c:view3D>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:varyColors val="0"/>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Revenue</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:invertIfNegative val="0"/>
          <c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt>
          <c:dLbls><c:dLbl><c:idx val="0"/><c:showVal val="1"/></c:dLbl><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:dLblPos val="outEnd"/><c:showVal val="1"/><c:separator>, </c:separator><c:showLeaderLines val="1"/><c:leaderLines/></c:dLbls>
          <c:trendline><c:name>Linear</c:name><c:trendlineType val="linear"/><c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>y = 2x</a:t></a:r></a:p></c:rich></c:tx><c:numFmt formatCode="0.00" sourceLinked="0"/></c:trendlineLbl></c:trendline>
          <c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="fixedVal"/><c:val val="5.5"/></c:errBars>
          <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
        <c:gapWidth val="150"/>
        <c:overlap val="-15"/>
        <c:axId val="100"/><c:axId val="200"/>
      </c:barChart>
      <c:lineChart>
        <c:grouping val="standard"/>
        <c:ser>
          <c:idx val="1"/><c:order val="1"/>
          <c:tx><c:v>Target</c:v></c:tx>
          <c:marker><c:symbol val="circle"/><c:size val="7"/></c:marker>
          <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt></c:numLit></c:val>
          <c:smooth val="1"/>
        </c:ser>
        <c:marker val="1"/>
        <c:smooth val="0"/>
        <c:axId val="100"/><c:axId val="200"/>
      </c:lineChart>
      <c:catAx>
        <c:axId val="100"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>
        <c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>
        <c:crossAx val="200"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="200"/><c:scaling><c:orientation val="minMax"/><c:max val="100"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>
        <c:majorGridlines/><c:numFmt formatCode="0.00" sourceLinked="0"/><c:crossAx val="100"/><c:crossesAt val="0"/>
        <c:crossBetween val="between"/><c:majorUnit val="25"/><c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits>
      </c:valAx>
      <c:dTable><c:showHorzBorder val="1"/><c:showKeys val="1"/></c:dTable>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/><c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="1"/>
    <c:dispBlanksAs val="gap"/>
    <c:showDLblsOverMax val="0"/>
  </c:chart>
  <c:externalData r:id="rId1"><c:autoUpdate val="1"/></c:externalData>
  <c:printSettings>
    <c:headerFooter alignWithMargins="1"><c:oddHeader>&amp;CReport</c:oddHeader></c:headerFooter>
    <c:pageMargins l="0.7" r="0.7" t="0.75" b="0.75" header="0.3" footer="0.3"/>
    <c:pageSetup paperSize="9" paperHeight="297mm" paperWidth="210mm" orientation="landscape" copies="2"/>
    <c:legacyDrawingHF r:id="rId2"/>
  </c:printSettings>
  <c:userShapes r:id="rId3"/>
</c:chartSpace>`);

        expect(chartPart.date1904).toBe(false);
        expect(chartPart.lang).toBe('en-US');
        expect(chartPart.style).toBe(12);
        expect(chartPart.clrMapOvr?.bg1).toBe('lt1');
        expect(chartPart.pivotSource).toEqual({ name: 'Sheet1!PivotTable1', fmtId: 1 });
        expect(chartPart.protection).toMatchObject({ chartObject: true, data: false });
        expect(chartPart.externalData).toEqual({ rId: 'rId1', autoUpdate: true });
        expect(chartPart.userShapesRId).toBe('rId3');
        expect(chartPart.printSettings?.pageMargins).toMatchObject({ l: 0.7, b: 0.75 });
        expect(chartPart.printSettings?.pageSetup).toMatchObject({
            paperSize: 9,
            paperHeight: '297mm',
            paperWidth: '210mm',
            orientation: 'landscape',
            copies: 2,
        });
        expect(chartPart.printSettings?.legacyDrawingHFRId).toBe('rId2');

        const titleTx = chartPart.chart.title?.tx;
        expect(titleTx?.type).toBe('rich');
        if (titleTx?.type === 'rich') {
            expect(drawingTextBodyToPlainText(titleTx.rich)).toBe('Combo Chart');
        }
        expect(chartPart.chart.legend?.legendPos).toBe('b');
        expect(chartPart.chart.legend?.legendEntries).toEqual([
            { idx: 1, delete: true, txPr: undefined },
        ]);
        expect(chartPart.chart.view3D).toMatchObject({ rotX: 15, rotY: 20, rAngAx: true });

        expect(chartPart.chart.plotArea.charts).toHaveLength(2);
        const bar = chartPart.chart.plotArea.charts[0];
        expect(bar?.type).toBe('barChart');
        if (bar?.type === 'barChart') {
            expect(bar.barDir).toBe('col');
            expect(bar.grouping).toBe('clustered');
            expect(bar.gapWidth).toBe(150);
            expect(bar.overlap).toBe(-15);
            expect(bar.axIds).toEqual([100, 200]);
            expect(bar.ser[0]?.trendlines[0]).toMatchObject({
                name: 'Linear',
                trendlineType: 'linear',
                dispRSqr: true,
                dispEq: true,
                trendlineLbl: {
                    numFmt: { formatCode: '0.00', sourceLinked: false },
                },
            });
            const trendLblTx = bar.ser[0]?.trendlines[0]?.trendlineLbl?.tx;
            expect(trendLblTx?.type).toBe('rich');
            if (trendLblTx?.type === 'rich') {
                expect(drawingTextBodyToPlainText(trendLblTx.rich)).toBe('y = 2x');
            }
            expect(bar.ser[0]?.errBars).toMatchObject({
                errDir: 'y',
                errBarType: 'both',
                errValType: 'fixedVal',
                val: 5.5,
            });
            expect(bar.ser[0]?.dLbls?.dLbls[0]).toMatchObject({ idx: 0, showVal: true });
        }

        const line = chartPart.chart.plotArea.charts[1];
        expect(line?.type).toBe('lineChart');
        if (line?.type === 'lineChart') {
            expect(line.ser[0]?.tx).toEqual({ type: 'v', v: 'Target' });
            expect(line.ser[0]?.marker).toMatchObject({ symbol: 'circle', size: 7 });
            expect(line.ser[0]?.val).toMatchObject({
                type: 'numLit',
                numLit: {
                    ptCount: 2,
                    pts: [
                        { idx: 0, v: '12', formatCode: undefined },
                        { idx: 1, v: '18', formatCode: undefined },
                    ],
                },
            });
        }

        expect(chartPart.chart.plotArea.axes).toHaveLength(2);
        const valAx = chartPart.chart.plotArea.axes[1];
        expect(valAx?.type).toBe('valAx');
        if (valAx?.type === 'valAx') {
            expect(valAx.scaling).toMatchObject({ min: 0, max: 100 });
            expect(valAx.crossesAt).toBe(0);
            expect(valAx.dispUnits).toEqual({ custUnit: undefined, builtInUnit: 'thousands' });
        }
        expect(chartPart.chart.plotArea.dTable).toMatchObject({
            showHorzBorder: true,
            showKeys: true,
        });

        const doc = chartPart.xmlDocument();
        expect(doc.root.name).toBe('chartSpace');
        expect(chartPart.xmlDocument()).toBe(doc);
    });

    it('parses Strict ChartML with percent-suffixed attributes, multiLvlStrRef, and pie/doughnut/scatter/bubble charts', () => {
        const strictChart = parseChartXml(`<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="${DRAWINGML_CHART_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
  <c:chart>
    <c:plotArea>
      <c:doughnutChart>
        <c:varyColors val="1"/>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:cat>
            <c:multiLvlStrRef>
              <c:f>Sheet1!$A$2:$B$3</c:f>
              <c:multiLvlStrCache>
                <c:ptCount val="2"/>
                <c:lvl><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:lvl>
                <c:lvl><c:pt idx="0"><c:v>2026</c:v></c:pt></c:lvl>
              </c:multiLvlStrCache>
            </c:multiLvlStrRef>
          </c:cat>
          <c:val><c:numLit><c:pt idx="0"><c:v>40</c:v></c:pt><c:pt idx="1"><c:v>60</c:v></c:pt></c:numLit></c:val>
        </c:ser>
        <c:firstSliceAng val="90"/>
        <c:holeSize val="50%"/>
      </c:doughnutChart>
      <c:bubbleChart>
        <c:ser>
          <c:idx val="1"/><c:order val="1"/>
          <c:xVal><c:numLit><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:xVal>
          <c:yVal><c:numLit><c:pt idx="0"><c:v>2</c:v></c:pt></c:numLit></c:yVal>
          <c:bubbleSize><c:numLit><c:pt idx="0"><c:v>10</c:v></c:pt></c:numLit></c:bubbleSize>
        </c:ser>
        <c:bubbleScale val="120%"/>
        <c:sizeRepresents val="w"/>
        <c:axId val="1"/><c:axId val="2"/>
      </c:bubbleChart>
      <c:dateAx>
        <c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/>
        <c:lblOffset val="100%"/><c:baseTimeUnit val="months"/>
      </c:dateAx>
      <c:valAx>
        <c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/>
      </c:valAx>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`);

        const doughnut = strictChart.chart.plotArea.charts[0];
        expect(doughnut?.type).toBe('doughnutChart');
        if (doughnut?.type === 'doughnutChart') {
            expect(doughnut.firstSliceAng).toBe(90);
            expect(doughnut.holeSize).toBe(50);
            expect(doughnut.ser[0]?.cat?.type).toBe('multiLvlStrRef');
            if (doughnut.ser[0]?.cat?.type === 'multiLvlStrRef') {
                expect(doughnut.ser[0].cat.multiLvlStrRef.multiLvlStrCache?.lvls).toHaveLength(2);
            }
        }
        const bubble = strictChart.chart.plotArea.charts[1];
        expect(bubble?.type).toBe('bubbleChart');
        if (bubble?.type === 'bubbleChart') {
            expect(bubble.bubbleScale).toBe(120);
            expect(bubble.sizeRepresents).toBe('w');
        }
        const dateAx = strictChart.chart.plotArea.axes[0];
        expect(dateAx?.type).toBe('dateAx');
        if (dateAx?.type === 'dateAx') {
            expect(dateAx.lblOffset).toBe(100);
            expect(dateAx.baseTimeUnit).toBe('months');
        }
        expect(strictChart.extLst).toEqual([]);
        expect(strictChart.chart.extLst).toEqual([]);

        const withExt =
            parseChartXml(`<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:c14="urn:example:c14">
            <c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart>
            <c:extLst>
                <c:ext uri="{ABCD}"><c14:style val="102"/></c:ext>
                <c:ext><c14:noUri/></c:ext>
            </c:extLst>
        </c:chartSpace>`);
        expect(withExt.extLst).toHaveLength(2);
        expect(withExt.extLst[0]?.uri).toBe('{ABCD}');
        expect(withExt.extLst[0]?.node.child('style', 'urn:example:c14')?.attr('val')).toBe('102');
        expect(withExt.extLst[1]?.uri).toBeUndefined();
        expect(withExt.extLst[1]?.node.child('noUri', 'urn:example:c14')).toBeDefined();
    });

    it('fails fast on malformed ChartML, Strict bare percentages, schema violations, and wrong cardinality', () => {
        // Wrong root
        expectChartError(`<notChart xmlns="${DRAWINGML_CHART_NS}"/>`);
        // Missing <c:chart>
        expectChartError(`<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"/>`);
        // Empty <c:plotArea>
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea/></c:chart></c:chartSpace>`,
        );
        // Bare integer percent in Strict ChartML must fail
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_STRICT_NS}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        // Transitional-only legacyDrawingHF in Strict must fail
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart><c:printSettings><c:legacyDrawingHF r:id="rId1"/></c:printSettings></c:chartSpace>`,
        );
        // Conflicting crosses + crossesAt on axis
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart/><c:valAx><c:axId val="1"/><c:scaling/><c:axPos val="l"/><c:crossAx val="2"/><c:crosses val="autoZero"/><c:crossesAt val="0"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
        );
        // Conflicting delete + showVal in dLbls
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:delete val="1"/><c:showVal val="1"/></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        // barChart with bar3DChart-only <c:gapDepth>
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:gapDepth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        // barChart with wrong axId count (only 1)
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:axId val="1"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        // Out-of-range style (max 48)
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:style val="49"/><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart></c:chartSpace>`,
        );
        // Empty <c:pivotSource/> missing required name/fmtId
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:pivotSource/><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart></c:chartSpace>`,
        );
        // Non-XML double syntax (hex/binary) on majorUnit & pageMargins
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart/><c:valAx><c:axId val="1"/><c:scaling/><c:axPos val="l"/><c:crossAx val="2"/><c:majorUnit val="0x10"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart><c:printSettings><c:pageMargins l="0x1" r="0.7" t="0.7" b="0.7" header="0.3" footer="0.3"/></c:printSettings></c:chartSpace>`,
        );
        // Invalid negative ST_PositiveUniversalMeasure on pageSetup
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart><c:printSettings><c:pageSetup paperHeight="-5cm"/></c:printSettings></c:chartSpace>`,
        );

        // ofPieChart custSplit preserves declared point indices vs omitted vs empty
        const ofPie = parseChartXml(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:ofPieChart><c:ofPieType val="pie"/><c:splitType val="cust"/><c:custSplit><c:secondPiePt val="2"/><c:secondPiePt val="4"/></c:custSplit></c:ofPieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        const ofPiePlot = ofPie.chart.plotArea.charts[0];
        expect(ofPiePlot?.type).toBe('ofPieChart');
        if (ofPiePlot?.type === 'ofPieChart') {
            expect(ofPiePlot.custSplit).toEqual([2, 4]);
        }
        const ofPieEmpty = parseChartXml(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:ofPieChart><c:ofPieType val="bar"/><c:custSplit/></c:ofPieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        expect(
            ofPieEmpty.chart.plotArea.charts[0]?.type === 'ofPieChart'
                ? ofPieEmpty.chart.plotArea.charts[0].custSplit
                : undefined,
        ).toEqual([]);
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:ofPieChart><c:ofPieType val="pie"/><c:custSplit><c:secondPiePt val="-1"/></c:custSplit></c:ofPieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
    });
});

describe('图表主体扩展', () => {
    const uri = '{56B9EC1D-385E-4148-901F-78D8002777C0}';
    const ns = 'http://schemas.microsoft.com/office/drawing/2017/03/chart';
    const wrap = (body: string, chartNs = DRAWINGML_CHART_NS) =>
        `<c:chartSpace xmlns:c="${chartNs}" xmlns:v="${ns}"><c:chart><c:plotArea><c:pieChart/></c:plotArea><c:extLst>${body}</c:extLst></c:chart></c:chartSpace>`;
    const payload = (body: string) => `<v:dataDisplayOptions16>${body}</v:dataDisplayOptions16>`;
    const ext = (body: string) => `<c:ext uri="${uri}">${body}</c:ext>`;

    it.each([
        ['', undefined],
        ['<v:dispNaAsBlank/>', false],
        ['<v:dispNaAsBlank val="0"/>', false],
        ['<v:dispNaAsBlank val="false"/>', false],
        ['<v:dispNaAsBlank val="1"/>', true],
        ['<v:dispNaAsBlank val=" true "/>', true],
    ] as const)('区分省略、默认值和显式开关 %s', (xml, dispNaAsBlank) => {
        const result = parseChartXml(wrap(ext(payload(xml))));
        expect(result.chart.extLst).toStrictEqual([
            { type: 'dataDisplayOptions16', uri, dispNaAsBlank },
        ]);
        expect(result.extLst).toEqual([]);
    });

    it('保留顺序、未知扩展、无 URI 的条目和 URI 大小写', () => {
        const body = `<c:ext>${payload('')}</c:ext>${ext(payload('')).replace(uri, uri.toLowerCase())}<c:ext uri="other"/>`;
        const list = parseChartXml(wrap(body, DRAWINGML_CHART_STRICT_NS)).chart.extLst;
        expect(list).toHaveLength(3);
        expect(list[0]?.type).toBe('unknown');
        if (list[0]?.type === 'unknown') {
            expect(list[0].uri).toBeUndefined();
            expect(list[0].node.child('dataDisplayOptions16', ns)).toBeDefined();
        }
        expect(list[1]).toMatchObject({ type: 'dataDisplayOptions16', uri: uri.toLowerCase() });
        expect(list[2]).toMatchObject({ type: 'unknown', uri: 'other' });
    });

    it.each([
        '<c:other/>',
        ext(''),
        ext('<c:dataDisplayOptions16/>'),
        ext(payload('') + payload('')),
        ext(payload('<c:dispNaAsBlank/>')),
        ext(payload('<v:dispNaAsBlank/><v:dispNaAsBlank/>')),
        ext(payload('<v:dispNaAsBlank val="on"/>')),
        ext(payload('<v:dispNaAsBlank><c:style/></v:dispNaAsBlank>')),
    ])('拒绝非法图表扩展 %#', (xml) => expectChartError(wrap(xml)));
});

describe('系列、数据点与单个标签的标识扩展', () => {
    const uri = '{C3380CC4-5D6E-409C-BE32-E72D297353CC}';
    const ns = 'http://schemas.microsoft.com/office/drawing/2014/chart';
    const val = '{00000004-bc34-c541-97f8-6527781ababe}';
    const id = `<x:uniqueId val="${val}"/>`;
    const ext = (body: string) => `<c:ext uri="${uri}">${body}</c:ext>`;
    const list = (body: string) => `<c:extLst>${body}</c:extLst>`;
    const wrap = (body: string, plot = 'pieChart', pre = '', chartNs = DRAWINGML_CHART_NS) =>
        `<c:chartSpace xmlns:c="${chartNs}" xmlns:x="${ns}"><c:chart><c:plotArea>
         <c:${plot}>${pre}<c:ser><c:idx val="0"/><c:order val="0"/>${body}</c:ser>
         ${plot === 'pieChart' ? '' : '<c:axId val="1"/><c:axId val="2"/>'}
         </c:${plot}></c:plotArea></c:chart></c:chartSpace>`;

    it.each([
        ['barChart', '<c:barDir val="col"/>'],
        ['lineChart', '<c:grouping val="standard"/>'],
        ['areaChart', ''],
        ['pieChart', ''],
        ['radarChart', '<c:radarStyle val="marker"/>'],
        ['scatterChart', '<c:scatterStyle val="marker"/>'],
        ['bubbleChart', ''],
        ['surfaceChart', ''],
    ])('读取 %s 的系列标识并保留大小写', (plot, pre) => {
        const xml = wrap(
            list(ext(id).replace(uri, uri.toLowerCase())),
            plot,
            pre,
            DRAWINGML_CHART_STRICT_NS,
        );
        const ser = parseChartXml(xml).chart.plotArea.charts[0]?.ser[0];
        expect(ser?.extLst).toStrictEqual([{ type: 'uniqueId', uri: uri.toLowerCase(), val }]);
    });

    it('仅按字符串读取 val，同一 URI 在图表根仍保留原节点', () => {
        const raw = list(ext('<x:uniqueId val="custom"/>'));
        const result = parseChartXml(wrap(raw).replace('</c:chartSpace>', `${raw}</c:chartSpace>`));
        expect(result.chart.plotArea.charts[0]?.ser[0]?.extLst).toStrictEqual([
            { type: 'uniqueId', uri, val: 'custom' },
        ]);
        expect(result.extLst[0]?.node.child('uniqueId', ns)?.attr('val')).toBe('custom');
    });

    it('保留未识别扩展、无 URI 条目及不同对象上相同的标识', () => {
        const mixed = list(`<c:ext><x:uniqueId/></c:ext>${ext(id)}<c:ext uri="other"/>`);
        const plot = parseChartXml(
            wrap(`
          <c:dPt><c:idx val="0"/>${mixed}</c:dPt>
          <c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/>${list(ext(id))}</c:dLbl></c:dLbls>
        `),
        ).chart.plotArea.charts[0];
        if (plot?.type !== 'pieChart') expect.unreachable();
        const ser = plot.ser[0];
        expect(ser?.extLst).toEqual([]);
        const extensions = ser?.dPts[0]?.extLst;
        expect(extensions?.map((e) => e.type)).toEqual(['unknown', 'uniqueId', 'unknown']);
        const first = extensions?.[0];
        if (first?.type !== 'unknown') expect.unreachable();
        expect(first.uri).toBeUndefined();
        expect(first.node.child('uniqueId', ns)).toBeDefined();
        expect(extensions?.[1]).toStrictEqual({ type: 'uniqueId', uri, val });
        expect(ser?.dLbls?.dLbls[0]?.extLst).toEqual([extensions?.[1]]);
    });

    it.each([
        list('<c:unexpected/>'),
        list(ext('')),
        list(ext('<x:uniqueId/>')),
        list(ext('<c:uniqueId val="other"/>')),
        list(ext('<x:uniqueID val="other"/>')),
        list(ext(id + id)),
        list(ext(`<x:uniqueId val="${val}"><c:idx/></x:uniqueId>`)),
        `<c:dPt><c:idx val="0"/>${list(ext(''))}</c:dPt>`,
        `<c:dLbls><c:dLbl><c:idx val="0"/>${list(ext(''))}</c:dLbl></c:dLbls>`,
    ])('拒绝已识别扩展的非法结构 %#', (body) => expectChartError(wrap(body)));
});

describe('数据标签集合的引导线扩展', () => {
    const uri = '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}';
    const ns = 'http://schemas.microsoft.com/office/drawing/2012/chart';
    const ext = (body: string) => `<c:ext uri="${uri}">${body}</c:ext>`;
    const list = (body: string) => `<c:extLst>${body}</c:extLst>`;
    function chart(labels: string, strict = false) {
        const c = strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS;
        const a = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        return `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}" xmlns:x="${ns}">
            <c:chart><c:plotArea><c:pieChart>
            <c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:showVal/></c:dLbls></c:ser>
            <c:dLbls>${labels}</c:dLbls></c:pieChart></c:plotArea></c:chart>
            </c:chartSpace>`;
    }

    it('分别保留标准引导线和 Strict 图表扩展，区分省略的 val 和显式布尔值', () => {
        const extra = ext(
            `<x:showLeaderLines/><x:leaderLines><c:spPr><a:ln w="12700"/></c:spPr></x:leaderLines>`,
        );
        const xml = chart(
            `<c:showLeaderLines val="0"/><c:leaderLines/>${list(extra.replace(uri, uri.toLowerCase()))}`,
            true,
        );
        const plot = parseChartXml(xml).chart.plotArea.charts[0];
        if (plot?.type !== 'pieChart') expect.unreachable();
        expect(plot.ser[0]?.dLbls?.extLst).toStrictEqual([]);
        expect(plot.dLbls?.showLeaderLines).toBe(false);
        expect(plot.dLbls?.leaderLines).toStrictEqual({ spPr: undefined });
        const entry = plot.dLbls?.extLst[0];
        if (entry?.type !== 'dataLabels') expect.unreachable();
        expect(entry.uri).toBe(uri.toLowerCase());
        expect(entry.children[0]).toStrictEqual({ type: 'showLeaderLines', val: undefined });
        expect(entry.children[1]).toMatchObject({
            type: 'leaderLines',
            spPr: { ln: { w: 12700 } },
        });
    });

    it('同一扩展中的相邻节点与重复声明保留顺序，空扩展与缺失的 URI 分开读取', () => {
        const children = `<x:layout><c:manualLayout/></x:layout>
            <x:showLeaderLines val="false"/><x:leaderLines/>
            <x:showLeaderLines val="true"/><a:showLeaderLines val="other"/>`;
        const all = `<c:ext><x:showLeaderLines val="other"/></c:ext>${ext(children)}${ext('')}<c:ext uri="other"/>`;
        const plot = parseChartXml(chart(list(all))).chart.plotArea.charts[0];
        if (plot?.type !== 'pieChart') expect.unreachable();
        expect(plot.dLbls?.showLeaderLines).toBeUndefined();
        const entries = plot.dLbls?.extLst ?? [];
        const first = entries[0];
        if (first?.type !== 'unknown') expect.unreachable();
        expect(first.uri).toBeUndefined();
        expect(first.node.child('showLeaderLines', ns)?.attr('val')).toBe('other');
        const entry = entries[1];
        if (entry?.type !== 'dataLabels') expect.unreachable();
        const layout = entry.children[0];
        if (layout?.type !== 'unknown') expect.unreachable();
        expect(layout.node.child('manualLayout', DRAWINGML_CHART_NS)).toBeDefined();
        expect(entry.children.slice(1, 4)).toStrictEqual([
            { type: 'showLeaderLines', val: false },
            { type: 'leaderLines', spPr: undefined },
            { type: 'showLeaderLines', val: true },
        ]);
        expect(entry.children[4]).toMatchObject({
            type: 'unknown',
            node: { namespace: DRAWINGML_MAIN_NS },
        });
        expect(entries[2]).toStrictEqual({ type: 'dataLabels', uri, children: [] });
        expect(entries[3]).toMatchObject({ type: 'unknown', uri: 'other' });
        expect(() => JSON.stringify(entries)).not.toThrow();
    });

    it.each([
        list('<c:wrong/>'),
        list(ext('<x:showLeaderLines val="yes"/>')),
        list(ext('<x:showLeaderLines><x:leaderLines/></x:showLeaderLines>')),
        list(ext('<x:leaderLines><c:spPr/><c:spPr/></x:leaderLines>')),
        list(ext('<x:leaderLines><c:spPr><a:ln w="-1"/></c:spPr></x:leaderLines>')),
        list(ext('')) + list(ext('')),
        `${list(ext(''))}<c:showLeaderLines/>`,
    ])('拒绝非法的开关、线条或扩展列表结构 %s', (body) => {
        expectChartError(chart(body));
    });
});

describe('图表样式分支', () => {
    const chart = '<c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart>';
    const wrap = (body: string, ns = DRAWINGML_CHART_NS) =>
        `<c:chartSpace xmlns:c="${ns}" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" xmlns:u="urn:other">${body}</c:chartSpace>`;
    const alternate = (branches: string) => `<m:AlternateContent>${branches}</m:AlternateContent>`;
    const choice = '<m:Choice Requires="v"><v:style val="148"/></m:Choice>';
    const fallback = '<m:Fallback><c:style val="48"/></m:Fallback>';
    const pair = alternate(choice + fallback);

    it('按命名空间识别样式，保留 Choice 顺序、Requires 原文和未知分支的位置', () => {
        const first = '<m:Choice Requires="u"><u:style val="0"/></m:Choice>';
        const branches = first + choice.replace('"v"', '" v  u "') + fallback;
        const part = parseChartXml(wrap(alternate(branches) + chart, DRAWINGML_CHART_STRICT_NS));
        expect(part.style).toBeUndefined();
        expect(part.styleAlternatives).toStrictEqual({
            choices: [
                {
                    requires: 'u',
                    requiresNamespaces: ['urn:other'],
                    style: undefined,
                    c14Style: undefined,
                },
                {
                    requires: ' v  u ',
                    requiresNamespaces: [
                        'http://schemas.microsoft.com/office/drawing/2007/8/2/chart',
                        'urn:other',
                    ],
                    style: undefined,
                    c14Style: 148,
                },
            ],
            fallback: { style: 48 },
        });
    });

    it('按各 Choice 的作用域解析前缀，保留重复项', () => {
        const first = '<m:Choice xmlns:u="urn:local" Requires="u u"><c:style val="2"/></m:Choice>';
        const next = '<m:Choice Requires="u"><c:style val="1"/></m:Choice>';
        const part = parseChartXml(wrap(alternate(first + next) + chart));
        expect(part.styleAlternatives?.choices.map((c) => c.requiresNamespaces)).toEqual([
            ['urn:local', 'urn:local'],
            ['urn:other'],
        ]);
    });

    it('标准样式可以单独出现在 Choice 中，区分空 Fallback 和省略', () => {
        const standard = '<m:Choice Requires="u"><c:style val="1"/></m:Choice>';
        const part = parseChartXml(wrap(alternate(standard) + chart));
        expect(part.styleAlternatives).toStrictEqual({
            choices: [
                { requires: 'u', requiresNamespaces: ['urn:other'], style: 1, c14Style: undefined },
            ],
            fallback: undefined,
        });
        expect(
            parseChartXml(wrap(alternate(`${standard}<m:Fallback/>`) + chart)).styleAlternatives
                ?.fallback,
        ).toStrictEqual({ style: undefined });
    });

    it('无关分支不占用样式位置，也不向下搜索同名元素', () => {
        const other = alternate('<m:Choice Requires="u"><u:other><v:style/></u:other></m:Choice>');
        expect(
            parseChartXml(wrap(other.replace('Requires="u"', 'Requires="unused"') + chart))
                .styleAlternatives,
        ).toBeUndefined();
        const part = parseChartXml(wrap(`${other}<c:style val="2"/>${chart}${other}`));
        expect(part.style).toBe(2);
        expect(part.styleAlternatives).toBeUndefined();
        expect(parseChartXml(wrap(chart)).styleAlternatives).toBeUndefined();
    });

    it.each([
        pair.replace('148', '1.2'),
        pair.replace('<v:style val="148"/>', '<v:style val="148"><c:style/></v:style>'),
        pair.replace('<c:style val="48"/>', '<v:style val="148"/>'),
        pair.replace('<m:Fallback>', '<m:Other/><m:Fallback>'),
        pair.replace('148', '149'),
        pair.replace('148', '100'),
        pair.replace(' val="148"', ''),
        pair.replace('"48"', '"0"'),
        pair.replace('"48"', '"49"'),
        pair.replace('"48"', '"47"'),
        ...['missing', 'v missing', '123', 'v:u', 'xmlns'].map((p) =>
            pair.replace('Requires="v"', `Requires="${p}"`),
        ),
        alternate(`<m:Choice Requires="unknown"><u:other/></m:Choice>${choice}${fallback}`),
        alternate(`<c:lang val="en-US"/>${choice}${fallback}`),
        alternate(`<c:style val="1"/>${choice}${fallback}`),
        alternate(`${choice}<v:style val="148"/>${fallback}`),
        alternate('<c:style val="1"/>'),
        pair.replace('Requires="v"', 'Requires=" "'),
        pair.replace('Requires=', 'm:Requires='),
        pair.replace('<m:Fallback>', '<m:Fallback xml:space="preserve">'),
        pair.replace('<m:AlternateContent>', '<m:AlternateContent invalid="1">'),
        pair.replace('</m:Choice>', '<c:style val="48"/></m:Choice>'),
        pair.replace('</m:Fallback>', '<c:style val="48"/></m:Fallback>'),
        alternate(choice),
        alternate(fallback),
        alternate(fallback + choice),
        alternate(choice + fallback + fallback),
        pair + pair,
        `${pair}<c:style val="1"/>`,
        `<c:style val="1"/>${pair}`,
        chart + pair,
    ])('拒绝非法样式或分支结构 %#', (xml) => {
        expectChartError(wrap(xml.startsWith(chart) ? xml : xml + chart));
    });
});
