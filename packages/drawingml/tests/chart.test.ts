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
            expect(valAx.dispUnits).toStrictEqual({
                custUnit: undefined,
                builtInUnit: 'thousands',
                dispUnitsLbl: undefined,
            });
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
        if (withExt.extLst[0]?.type !== 'unknown') expect.fail('应保留未知扩展');
        expect(withExt.extLst[0]?.node.child('style', 'urn:example:c14')?.attr('val')).toBe('102');
        expect(withExt.extLst[1]?.uri).toBeUndefined();
        if (withExt.extLst[1]?.type !== 'unknown') expect.fail('应保留未知扩展');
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
        // Conflicting delete + showVal in single <c:dLbl> (still strict)
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/><c:showVal val="1"/></c:dLbl></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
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

describe('三维图表表面和图片选项', () => {
    const wrap = (surfaces: string, strict = false, plot = '<c:pie3DChart/>') =>
        `<c:chartSpace xmlns:c="${strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}">
        <c:chart>${surfaces}<c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`;
    const floor = (v: string) => `<c:floor><c:thickness val="${v}"/></c:floor>`;
    const options = (v: string) => `<c:pictureOptions>${v}</c:pictureOptions>`;
    const stack = '<c:pictureFormat val="stackScale"/>';
    const unit = (v: string) => `<c:pictureStackUnit val="${v}"/>`;

    it('区分缺省、空表面、空图片选项和显式零', () => {
        const chart = parseChartXml(
            wrap('<c:floor/><c:sideWall><c:thickness val="0"/><c:pictureOptions/></c:sideWall>'),
        ).chart;
        expect(chart.floor).toStrictEqual({
            thickness: undefined,
            spPr: undefined,
            pictureOptions: undefined,
            extLst: [],
        });
        expect(chart.sideWall?.thickness).toBe(0);
        expect(chart.sideWall?.pictureOptions).toStrictEqual({
            applyToFront: undefined,
            applyToSides: undefined,
            applyToEnd: undefined,
            pictureFormat: undefined,
            pictureStackUnit: undefined,
        });
        expect(chart.backWall).toBeUndefined();
    });

    it.each([false, true])('保留百分数字面量和未知扩展，Strict = %s', (strict) => {
        const chart = parseChartXml(
            wrap(
                `${floor('007%')}<c:backWall>
        <c:spPr><a:noFill/></c:spPr>
        <c:pictureOptions><c:pictureFormat val="stretch"/></c:pictureOptions>
        <c:extLst><c:ext uri="custom"><a:x/></c:ext><c:ext/></c:extLst>
        </c:backWall>`,
                strict,
            ),
        ).chart;
        expect(chart.floor?.thickness).toBe('007%');
        expect(chart.backWall?.pictureOptions?.pictureFormat).toBe('stretch');
        expect(chart.backWall?.extLst.map((x) => x.uri)).toEqual(['custom', undefined]);
        expect(chart.backWall?.extLst[0]?.node.rawStr()).toContain('<a:x/>');
    });

    it('裸整数仅用于 Transitional，按 unsignedInt 读取', () => {
        expect(parseChartXml(wrap(floor('4294967295'))).chart.floor?.thickness).toBe(4294967295);
        expectChartError(wrap(floor('7'), true));
    });

    it('读取面积图系列和数据点的独立选项，忽略其他命名空间同名元素', () => {
        const plot = `<c:areaChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/>
          <c:pictureOptions><a:applyToFront val="0"/><c:applyToFront/><c:applyToSides val="0"/><c:applyToEnd val="true"/>${stack}${unit('2.5E-1')}</c:pictureOptions>
          <c:dPt><c:idx val="2"/><c:pictureOptions><c:pictureFormat val="stack"/></c:pictureOptions></c:dPt>
        </c:ser><c:axId val="1"/><c:axId val="2"/></c:areaChart>`;
        expect(parseChartXml(wrap('', false, plot)).chart.plotArea.charts[0]?.ser[0]).toMatchObject(
            {
                pictureOptions: {
                    applyToFront: true,
                    applyToSides: false,
                    applyToEnd: true,
                    pictureFormat: 'stackScale',
                    pictureStackUnit: 0.25,
                },
                dPts: [
                    { idx: 2, pictureOptions: { applyToFront: undefined, pictureFormat: 'stack' } },
                ],
            },
        );
    });

    it.each([
        '<c:thickness/>',
        '<c:thickness val="0"><c:extLst/></c:thickness>',
        ...['-1', '-0%', '4294967296', '1.2%', '%', 'x'].map((v) => `<c:thickness val="${v}"/>`),
        '<c:spPr/><c:thickness val="1"/>',
        '<c:pictureOptions/><c:pictureOptions/>',
        '<c:extLst/><c:spPr/>',
        '<c:extLst><c:bad/></c:extLst>',
        '<c:other/>',
        ...[
            '<c:applyToFront val="no"/>',
            '<c:applyToEnd/><c:applyToEnd/>',
            '<c:applyToEnd/><c:applyToSides/>',
            '<c:applyToFront><c:other/></c:applyToFront>',
            '<c:pictureFormat/>',
            '<c:pictureFormat val="tile"/>',
            '<c:other/>',
            unit('1'),
            `<c:pictureFormat val="stack"/>${unit('2')}`,
            `${stack}<c:pictureStackUnit/>`,
            ...['-1', '0', 'NaN', 'INF', '1e400', '0x10'].map((v) => `${stack}${unit(v)}`),
        ].map(options),
    ])('拒绝非法表面或图片声明 %s', (content) =>
        expectChartError(wrap(`<c:floor>${content}</c:floor>`)),
    );
});

describe('图表垂直线、高低点连线和涨跌柱', () => {
    function wrap(content: string, kind = 'lineChart', strict = false) {
        const c = strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS;
        const a = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        const start =
            kind === 'stockChart'
                ? [0, 1, 2]
                      .map((i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/></c:ser>`)
                      .join('')
                : '<c:grouping val="standard"/>';
        return `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart><c:plotArea><c:${kind}>
            ${start}${content}<c:axId val="1"/><c:axId val="2"/>${kind.includes('3D') ? '<c:axId val="3"/>' : ''}
        </c:${kind}></c:plotArea></c:chart></c:chartSpace>`;
    }
    const bars = (inner: string) => `<c:upDownBars>${inner}</c:upDownBars>`;
    const gap = (val: string) => `<c:gapWidth val="${val}"/>`;
    const plot = (content: string, kind = 'lineChart', strict = false) =>
        parseChartXml(wrap(content, kind, strict)).chart.plotArea.charts[0];

    it.each(['lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'stockChart'])(
        '%s 保留空垂直线和线条属性',
        (kind) => {
            expect(plot('', kind)).toMatchObject({ dropLines: undefined });
            expect(plot('<c:dropLines/>', kind)).toMatchObject({ dropLines: { spPr: undefined } });
            expect(
                plot('<c:dropLines><c:spPr><a:ln w="9000"/></c:spPr></c:dropLines>', kind, true),
            ).toMatchObject({ dropLines: { spPr: { ln: { w: 9000 } } } });
        },
    );
    it.each(['lineChart', 'stockChart'])('%s 保留涨跌柱两侧、线条和扩展声明', (kind) => {
        expect(plot('', kind)).toMatchObject({ hiLowLines: undefined, upDownBars: undefined });
        expect(plot(bars(''), kind)).toMatchObject({
            upDownBars: { gapWidth: undefined, upBars: undefined, downBars: undefined, extLst: [] },
        });
        const xml = `<c:hiLowLines/><c:upDownBars>
            <a:gapWidth val="12"/><c:gapWidth val="0"/>
            <c:upBars><c:spPr><a:noFill/></c:spPr></c:upBars><c:downBars/>
            <c:extLst><c:ext uri="other"><a:item/></c:ext><c:ext/></c:extLst>
        </c:upDownBars>`;
        const p = plot(xml, kind);
        expect(p).toMatchObject({
            hiLowLines: { spPr: undefined },
            upDownBars: {
                gapWidth: 0,
                upBars: { spPr: { fill: { type: 'noFill' } } },
                downBars: { spPr: undefined },
                extLst: [
                    { type: 'unknown', uri: 'other' },
                    { type: 'unknown', uri: undefined },
                ],
            },
        });
        if (p?.type !== 'lineChart' && p?.type !== 'stockChart') throw new Error('missing plot');
        expect(p.upDownBars?.extLst[0]?.node.rawStr()).toContain('<a:item/>');
    });
    it('允许单侧，间距元素存在时才使用缺省值', () => {
        expect(plot(bars('<c:upBars/>'))).toMatchObject({
            upDownBars: { gapWidth: undefined, upBars: { spPr: undefined }, downBars: undefined },
        });
        expect(plot(bars('<c:gapWidth/><c:downBars/>'), 'stockChart', true)).toMatchObject({
            upDownBars: { gapWidth: 150, upBars: undefined, downBars: { spPr: undefined } },
        });
        expect(plot(bars(gap('+72')))).toMatchObject({ upDownBars: { gapWidth: 72 } });
        expect(plot(bars(gap('500')))).toMatchObject({ upDownBars: { gapWidth: 500 } });
        expect(plot(bars(gap('025%')))).toMatchObject({ upDownBars: { gapWidth: 25 } });
        expect(plot(bars(gap('500%')), 'lineChart', true)).toMatchObject({
            upDownBars: { gapWidth: 500 },
        });
        expectChartError(wrap(bars(gap('0')), 'lineChart', true));
    });
    it.each(['line3DChart', 'areaChart', 'area3DChart'])('%s 不允许高低点连线和涨跌柱', (kind) => {
        expectChartError(wrap('<c:hiLowLines/>', kind));
        expectChartError(wrap(bars(''), kind));
    });
    it.each([
        '<c:dropLines><c:spPr/><c:spPr/></c:dropLines>',
        '<c:hiLowLines><c:other/></c:hiLowLines>',
        '<c:hiLowLines/><c:dropLines/>',
        '<c:upDownBars/><c:upDownBars/>',
        ...['-1', '-0%', '501', '501%', '0.5%', 'x', ''].map((v) => bars(gap(v))),
        ...[
            '<c:gapWidth><c:spPr/></c:gapWidth>',
            '<c:upBars/><c:gapWidth/>',
            '<c:downBars/><c:upBars/>',
            '<c:gapWidth/><c:gapWidth/>',
            '<c:upBars/><c:upBars/>',
            '<c:downBars><c:spPr/><c:spPr/></c:downBars>',
            '<c:upBars><c:extLst/></c:upBars>',
            '<c:extLst/><c:downBars/>',
            '<c:extLst><c:other/></c:extLst>',
            '<c:other/>',
        ].map(bars),
    ])('拒绝无效线条或涨跌柱 %s', (content) => expectChartError(wrap(content)));
});

describe('数值轴显示单位标签', () => {
    const ref = '<c:tx><c:strRef><c:f>Data!$A$1</c:f></c:strRef></c:tx>';
    function xml(label: string) {
        return `<c:chartSpace xmlns:c="${DRAWINGML_CHART_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}">
            <c:chart><c:plotArea>
            <c:lineChart><c:grouping val="standard"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>
            <c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/>
            <c:dispUnits><c:custUnit val="2500"/>${label}</c:dispUnits></c:valAx>
            </c:plotArea></c:chart></c:chartSpace>`;
    }
    function units(label: string) {
        const axis = parseChartXml(xml(label)).chart.plotArea.axes[0];
        if (axis?.type !== 'valAx') expect.unreachable();
        return axis.dispUnits;
    }

    it('区分省略、空标签及仅含引用的标签', () => {
        expect(units('')).toStrictEqual({
            custUnit: 2500,
            builtInUnit: undefined,
            dispUnitsLbl: undefined,
        });
        expect(units('<c:dispUnitsLbl/>')?.dispUnitsLbl).toStrictEqual({
            layout: undefined,
            tx: undefined,
            spPr: undefined,
            txPr: undefined,
        });
        expect(units(`<c:dispUnitsLbl>${ref}</c:dispUnitsLbl>`)?.dispUnitsLbl?.tx).toEqual({
            type: 'strRef',
            strRef: { f: 'Data!$A$1', strCache: undefined },
        });
    });

    it('Strict 依次保留布局、引用、形状属性和文字属性', () => {
        const label = units(`<c:dispUnitsLbl><c:layout/>${ref}
            <c:spPr><a:noFill/></c:spPr>
            <c:txPr><a:bodyPr/><a:p><a:endParaRPr lang="en-US"/></a:p></c:txPr>
            </c:dispUnitsLbl><c:extLst/>`)?.dispUnitsLbl;
        expect(label?.layout).toStrictEqual({ manualLayout: undefined });
        expect(label?.tx?.type).toBe('strRef');
        expect(label?.spPr?.fill?.type).toBe('noFill');
        expect(label?.txPr?.paragraphs[0]?.endParaRPr?.lang).toBe('en-US');
    });

    it.each([
        '<c:layout/><c:layout/>',
        ref + ref,
        '<c:spPr/><c:spPr/>',
        `${ref}<c:layout/>`,
        `<c:spPr/>${ref}`,
        '<c:txPr><a:bodyPr/><a:p/></c:txPr>'.repeat(2),
        '<c:txPr><a:bodyPr/><a:p/></c:txPr><c:spPr/>',
        '<c:overlay/>',
        '<c:extLst/>',
        '<c:tx/>',
        '<c:txPr/>',
        '<c:spPr><a:ln w="-1"/></c:spPr>',
    ])('拒绝单位标签内重复、乱序或非法的声明 %#', (content) => {
        expectChartError(xml(`<c:dispUnitsLbl>${content}</c:dispUnitsLbl>`));
    });
});

describe('透视图格式', () => {
    const wrap = (formats: string, strict = false) =>
        `<c:chartSpace xmlns:c="${strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}"
                       xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}">
            <c:chart>${formats}<c:plotArea><c:pieChart/></c:plotArea></c:chart>
        </c:chartSpace>`;
    const index = '<c:idx val="3"/>';
    const list = (content: string) =>
        `<c:pivotFmts><c:pivotFmt>${content}</c:pivotFmt></c:pivotFmts>`;

    it('区分省略和空列表，跳过其他命名空间的同名元素', () => {
        expect(parseChartXml(wrap('')).chart.pivotFmts).toBeUndefined();
        expect(parseChartXml(wrap('<c:pivotFmts/>')).chart.pivotFmts).toEqual([]);
        expect(
            parseChartXml(wrap('<c:pivotFmts><a:pivotFmt/></c:pivotFmts>')).chart.pivotFmts,
        ).toEqual([]);
    });

    it.each([false, true])('保留声明顺序、原始索引和未知扩展，Strict = %s', (strict) => {
        const xml = wrap(
            `<c:pivotFmts>
            <c:pivotFmt>
                <c:idx val="4294967295"/>
                <c:spPr><a:noFill/></c:spPr>
                <c:txPr><a:bodyPr/><a:p><a:r><a:t>Item</a:t></a:r></a:p></c:txPr>
                <c:marker><c:symbol val="circle"/><c:size val="8"/></c:marker>
                <c:dLbl><c:idx val="9"/><c:showVal val="0"/></c:dLbl>
                <c:extLst><c:ext uri="custom"><a:payload/></c:ext><c:ext/></c:extLst>
            </c:pivotFmt>
            <c:pivotFmt><a:idx val="7"/>${index}</c:pivotFmt>
            <c:pivotFmt>${index}</c:pivotFmt>
        </c:pivotFmts>`,
            strict,
        );
        const formats = parseChartXml(xml).chart.pivotFmts;
        expect(formats?.map((f) => f.idx)).toEqual([4294967295, 3, 3]);
        expect(formats?.[0]).toMatchObject({
            spPr: { fill: { type: 'noFill' } },
            marker: { symbol: 'circle', size: 8 },
            dLbl: { idx: 9, showVal: false },
            extLst: [
                { type: 'unknown', uri: 'custom' },
                { type: 'unknown', uri: undefined },
            ],
        });
        const text = formats?.[0]?.txPr;
        expect(text && drawingTextBodyToPlainText(text)).toBe('Item');
        expect(formats?.[0]?.extLst[0]?.node.rawStr()).toContain('<a:payload/>');
        expect(formats?.[1]).toStrictEqual({
            idx: 3,
            spPr: undefined,
            txPr: undefined,
            marker: undefined,
            dLbl: undefined,
            extLst: [],
        });
    });

    it.each([
        '<c:pivotFmts><c:idx val="1"/></c:pivotFmts>',
        list(''),
        list('<a:idx val="1"/>'),
        list('<c:idx/>'),
        list('<c:idx val="4294967296"/>'),
        list('<c:idx val="-1"/>'),
        list('<c:idx val="1.5"/>'),
        list('<c:idx val="1"><c:idx val="2"/></c:idx>'),
        list(index + index),
        list(`<c:marker/>${index}`),
        list(`${index}<c:marker/><c:spPr/>`),
        list(`${index}<c:spPr/><c:spPr/>`),
        list(`${index}<c:marker><c:size val="1"/></c:marker>`),
        list(`${index}<c:dLbl/>`),
        list(`${index}<c:extLst/><c:dLbl><c:idx val="0"/></c:dLbl>`),
        list(`${index}<c:extLst><c:idx val="1"/></c:extLst>`),
        list(`${index}<c:other/>`),
        '<c:pivotFmts/><c:pivotFmts/>',
        '<c:view3D/><c:pivotFmts/>',
    ])('拒绝非法透视图格式 %s', (xml) => expectChartError(wrap(xml)));
});

describe('曲面图色带格式', () => {
    function surface(content: string, strict = false) {
        const c = strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS;
        const a = strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS;
        return `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart><c:plotArea>
            <c:surfaceChart>${content}<c:axId val="1"/><c:axId val="2"/></c:surfaceChart>
        </c:plotArea></c:chart></c:chartSpace>`;
    }

    it('区分省略、空集合和只有索引的色带', () => {
        const plot = (content: string) => parseChartXml(surface(content)).chart.plotArea.charts[0];
        expect(plot('')).toHaveProperty('bandFmts', undefined);
        expect(plot('<c:bandFmts/>')).toMatchObject({ bandFmts: [] });
        expect(
            plot('<c:bandFmts><c:bandFmt><c:idx val="0"/></c:bandFmt></c:bandFmts>'),
        ).toMatchObject({
            bandFmts: [{ idx: 0, spPr: undefined }],
        });
    });

    it('Strict 下按原顺序保留色带声明、重复索引与完整 unsignedInt 范围', () => {
        const xml = surface(
            `<c:bandFmts>
            <c:bandFmt><c:idx val="4294967295"/><c:spPr><a:noFill/></c:spPr></c:bandFmt>
            <c:bandFmt><c:idx val="+2"/><c:spPr/></c:bandFmt>
            <c:bandFmt><c:idx val="2"/></c:bandFmt>
        </c:bandFmts>`,
            true,
        );
        expect(parseChartXml(xml).chart.plotArea.charts[0]).toMatchObject({
            bandFmts: [
                { idx: 4294967295, spPr: { fill: { type: 'noFill' } } },
                { idx: 2, spPr: { fill: undefined } },
                { idx: 2, spPr: undefined },
            ],
        });
    });

    it.each([
        '<c:bandFmts/><c:bandFmts/>',
        '<c:axId val="3"/><c:bandFmts/>',
        '<c:bandFmts><c:idx val="1"/></c:bandFmts>',
        '<c:bandFmts><c:bandFmt/></c:bandFmts>',
        ...[
            '<c:idx/>',
            '<c:idx val="-1"/>',
            '<c:idx val="4294967296"/>',
            '<c:idx val="1.5"/>',
            '<c:idx val="0"/><c:idx val="1"/>',
            '<c:spPr/><c:idx val="1"/>',
            '<c:idx val="1"/><c:spPr/><c:spPr/>',
            '<c:idx val="1"/><c:extLst/>',
            '<c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="bad"/></a:solidFill></c:spPr>',
        ].map((child) => `<c:bandFmts><c:bandFmt>${child}</c:bandFmt></c:bandFmts>`),
    ])('拒绝非法色带声明 %s', (content) => {
        expectChartError(surface(content));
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

describe('系列子元素顺序与基数', () => {
    const idx = '<c:idx val="0"/>';
    const order = '<c:order val="0"/>';
    const cat = '<c:cat><c:strRef><c:f>A1</c:f></c:strRef></c:cat>';
    const val = '<c:val><c:numRef><c:f>B1</c:f></c:numRef></c:val>';
    const invert = '<c:invertIfNegative val="0"/>';
    const smooth = '<c:smooth val="0"/>';
    const wrap = (body: string, plot = 'barChart') =>
        `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea>
          <c:${plot}>${plot === 'barChart' ? '<c:barDir val="col"/>' : '<c:grouping val="standard"/>'}
            <c:ser>${body}</c:ser><c:axId val="1"/><c:axId val="2"/>
          </c:${plot}></c:plotArea></c:chart></c:chartSpace>`;

    it.each([
        {
            plot: 'barChart',
            canonical: invert + cat + val,
            reordered: cat + val + invert,
            flag: 'invertIfNegative',
            elements: ['invertIfNegative'],
        },
        {
            plot: 'lineChart',
            canonical: cat + val + smooth,
            reordered: smooth + cat + val,
            flag: 'smooth',
            elements: ['cat', 'val'],
        },
    ])('保留 $plot 乱序声明并逐项记录诊断', ({ plot, canonical, reordered, flag, elements }) => {
        const original = parseChartXml(wrap(idx + order + canonical, plot));
        expect(original.diagnostics).toStrictEqual([]);
        const part = parseChartXml(wrap(idx + order + reordered, plot));
        expect(part.chart).toStrictEqual(original.chart);
        expect(part.chart.plotArea.charts[0]?.ser[0]).toMatchObject({
            [flag]: false,
            cat: { strRef: { f: 'A1' } },
            val: { numRef: { f: 'B1' } },
        });
        expect(part.diagnostics).toStrictEqual(
            elements.map((element) => ({
                code: 'OUT_OF_ORDER_ELEMENT',
                path: '/xl/charts/chart1.xml',
                message: `Out-of-order <c:${element}> in <c:ser> in /xl/charts/chart1.xml`,
                element,
            })),
        );
    });

    it.each([
        idx,
        order,
        idx + order + idx,
        idx + order + order,
        idx + order + invert + invert,
        idx + order + cat + val + cat,
        idx + order + val + cat + val,
        idx + order + val + invert + invert,
        `${idx}${order}${val}<c:dPt><c:idx val="0"/></c:dPt>`,
    ])('拒绝缺少必填项、重复单次元素或可重复元素乱序 %#', (body) => {
        expectChartError(wrap(body));
    });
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
        if (result.extLst[0]?.type !== 'unknown') expect.fail('应保留未知扩展');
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

    it('扩展样式不补回退，也不覆盖原有的回退编号', () => {
        const read = (body: string) =>
            parseChartXml(wrap(alternate(body) + chart)).styleAlternatives;
        expect(read(choice)?.choices[0]?.c14Style).toBe(148);
        expect(read(choice)?.fallback).toBeUndefined();
        expect(read(choice + fallback.replace('48', '47'))).toMatchObject({
            choices: [{ c14Style: 148 }],
            fallback: { style: 47 },
        });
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

describe('原生 Office 图表兼容（#173 / #174）', () => {
    it('接受 Excel 16 原生写出的 <c:extLst> 位于 <c:showDLblsOverMax> 之前（零诊断）', () => {
        const parsed = parseChartXml(`
            <c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:a="${DRAWINGML_MAIN_NS}">
              <c:chart>
                <c:plotArea>
                  <c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/></c:ser></c:pieChart>
                </c:plotArea>
                <c:dispBlanksAs val="gap"/>
                <c:extLst>
                  <c:ext uri="{56B9EC1D-385E-4148-901F-78D8002777C0}" xmlns:c16r3="http://schemas.microsoft.com/office/drawing/2017/03/chart">
                    <c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16>
                  </c:ext>
                </c:extLst>
                <c:showDLblsOverMax val="0"/>
              </c:chart>
            </c:chartSpace>
        `);
        expect(parsed.diagnostics).toEqual([]);
        expect(parsed.chart.dispBlanksAs).toBe('gap');
        expect(parsed.chart.showDLblsOverMax).toBe(false);
        expect(parsed.chart.extLst).toEqual([
            {
                type: 'dataDisplayOptions16',
                uri: '{56B9EC1D-385E-4148-901F-78D8002777C0}',
                dispNaAsBlank: true,
            },
        ]);
    });

    it('仍拒绝重复 <c:extLst>、重复 <c:showDLblsOverMax> 或前置元素出现在两者之后', () => {
        const plot =
            '<c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:order val="0"/></c:ser></c:pieChart></c:plotArea>';
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart>${plot}<c:extLst/><c:extLst/></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart>${plot}<c:extLst/><c:showDLblsOverMax val="0"/><c:showDLblsOverMax val="1"/></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart>${plot}<c:extLst/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart>${plot}<c:showDLblsOverMax val="0"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`,
        );
    });

    it('接受原生 PowerPoint 16 写出的有符号 32 位负整数 <c:axId> 与 <c:crossAx> 并保留原值（零诊断）', () => {
        const parsed = parseChartXml(`
            <c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:a="${DRAWINGML_MAIN_NS}">
              <c:chart>
                <c:plotArea>
                  <c:barChart>
                    <c:barDir val="col"/><c:grouping val="clustered"/>
                    <c:ser><c:idx val="0"/><c:order val="0"/></c:ser>
                    <c:axId val="-2131847080"/><c:axId val="-2132247848"/>
                  </c:barChart>
                  <c:catAx><c:axId val="-2131847080"/><c:scaling/><c:axPos val="b"/><c:crossAx val="-2132247848"/></c:catAx>
                  <c:valAx><c:axId val="-2132247848"/><c:scaling/><c:axPos val="l"/><c:crossAx val="-2131847080"/></c:valAx>
                </c:plotArea>
              </c:chart>
            </c:chartSpace>
        `);
        expect(parsed.diagnostics).toEqual([]);
        const plot = parsed.chart.plotArea.charts[0];
        if (plot?.type !== 'barChart') expect.unreachable();
        expect(plot.axIds).toEqual([-2131847080, -2132247848]);
        expect(parsed.chart.plotArea.axes.map((a) => [a.axId, a.crossAx])).toEqual([
            [-2131847080, -2132247848],
            [-2132247848, -2131847080],
        ]);
    });

    it('保留无符号 32 位上限且拒绝越界或非法 <c:axId> / <c:crossAx>', () => {
        const parsed = parseChartXml(`
            <c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}">
              <c:chart>
                <c:plotArea>
                  <c:barChart><c:barDir val="col"/><c:axId val="-2147483648"/><c:axId val="4294967295"/></c:barChart>
                  <c:catAx><c:axId val="-2147483648"/><c:scaling/><c:axPos val="b"/><c:crossAx val="4294967295"/></c:catAx>
                  <c:valAx><c:axId val="4294967295"/><c:scaling/><c:axPos val="l"/><c:crossAx val="-2147483648"/></c:valAx>
                </c:plotArea>
              </c:chart>
            </c:chartSpace>
        `);
        const plot = parsed.chart.plotArea.charts[0];
        if (plot?.type !== 'barChart') expect.unreachable();
        expect(plot.axIds).toEqual([-2147483648, 4294967295]);

        // Below INT32_MIN or above UINT32_MAX or non-integer must still fail fast
        for (const bad of ['-2147483649', '4294967296', '1.5', '0x10', '']) {
            expectChartError(
                `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:axId val="${bad}"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
            );
            expectChartError(
                `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart/><c:valAx><c:axId val="1"/><c:scaling/><c:axPos val="l"/><c:crossAx val="${bad}"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`,
            );
        }
    });
});

describe('第三方图表非标兼容与 PartDiagnostic（#178 / #177 #3）', () => {
    it('放行 <c:dLbls> 中 <c:delete> 与 EG_DLblShared 并存并仅记录一次 CONFLICTING_ELEMENTS', () => {
        const parsed = parseChartXml(`
            <c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:a="${DRAWINGML_MAIN_NS}">
              <c:chart>
                <c:plotArea>
                  <c:pieChart>
                    <c:ser><c:idx val="0"/><c:order val="0"/></c:ser>
                    <c:dLbls>
                      <c:delete val="0"/>
                      <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200"/></a:pPr></a:p></c:txPr>
                      <c:dLblPos val="outEnd"/>
                      <c:showPercent val="1"/>
                    </c:dLbls>
                  </c:pieChart>
                </c:plotArea>
              </c:chart>
            </c:chartSpace>
        `);
        const plot = parsed.chart.plotArea.charts[0];
        if (plot?.type !== 'pieChart') expect.unreachable();
        expect(plot.dLbls?.delete).toBe(false);
        expect(plot.dLbls?.dLblPos).toBe('outEnd');
        expect(plot.dLbls?.showPercent).toBe(true);
        expect(plot.dLbls?.txPr).toBeDefined();
        expect(parsed.diagnostics).toEqual([
            expect.objectContaining({
                code: 'CONFLICTING_ELEMENTS',
                element: 'dLbls',
                path: '/xl/charts/chart1.xml',
            }),
        ]);

        // Also accepts EG_DLblShared followed by <c:delete val="1"/> before <c:extLst>
        const reversed = parseChartXml(`
            <c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}">
              <c:chart>
                <c:plotArea>
                  <c:pieChart>
                    <c:ser><c:idx val="0"/><c:order val="0"/></c:ser>
                    <c:dLbls>
                      <c:showPercent val="1"/>
                      <c:delete val="1"/>
                      <c:extLst/>
                    </c:dLbls>
                  </c:pieChart>
                </c:plotArea>
              </c:chart>
            </c:chartSpace>
        `);
        const revPlot = reversed.chart.plotArea.charts[0];
        if (revPlot?.type !== 'pieChart') expect.unreachable();
        expect(revPlot.dLbls?.delete).toBe(true);
        expect(revPlot.dLbls?.showPercent).toBe(true);
        expect(reversed.diagnostics).toEqual([
            expect.objectContaining({
                code: 'CONFLICTING_ELEMENTS',
                element: 'dLbls',
                path: '/xl/charts/chart1.xml',
            }),
        ]);
    });

    it('放行 <c:dLbls> 中乱序出现在 <c:showBubbleSize> 后的 <c:dLblPos> 并记录 OUT_OF_ORDER_ELEMENT', () => {
        const parsed = parseChartXml(`
            <c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}">
              <c:chart>
                <c:plotArea>
                  <c:pieChart>
                    <c:ser><c:idx val="0"/><c:order val="0"/></c:ser>
                    <c:dLbls>
                      <c:showVal val="1"/>
                      <c:showBubbleSize val="0"/>
                      <c:dLblPos val="bestFit"/>
                      <c:showLeaderLines val="1"/>
                    </c:dLbls>
                  </c:pieChart>
                </c:plotArea>
              </c:chart>
            </c:chartSpace>
        `);
        const plot = parsed.chart.plotArea.charts[0];
        if (plot?.type !== 'pieChart') expect.unreachable();
        expect(plot.dLbls?.dLblPos).toBe('bestFit');
        expect(plot.dLbls?.showVal).toBe(true);
        expect(plot.dLbls?.showBubbleSize).toBe(false);
        expect(plot.dLbls?.showLeaderLines).toBe(true);
        expect(parsed.diagnostics).toEqual([
            expect.objectContaining({
                code: 'OUT_OF_ORDER_ELEMENT',
                element: 'dLblPos',
                path: '/xl/charts/chart1.xml',
            }),
        ]);
    });

    it('仍拒绝 <c:dLbls> 中重复 <c:delete>、重复/非法/extLst 后的 <c:dLblPos> 及位于 delete 后的 <c:dLbl>', () => {
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:delete val="0"/><c:delete val="1"/></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:extLst/><c:delete val="0"/></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:delete val="0"/><c:dLbl><c:idx val="0"/></c:dLbl></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:dLblPos val="ctr"/><c:showVal val="1"/><c:dLblPos val="bestFit"/></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:extLst/><c:dLblPos val="bestFit"/></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:showBubbleSize val="0"/><c:dLblPos val="invalidPos"/></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
        // Non-EG_DLblShared sibling after <c:delete> must still fail fast
        expectChartError(
            `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}"><c:chart><c:plotArea><c:pieChart><c:dLbls><c:delete val="1"/><c:showDLblsOverMax val="1"/></c:dLbls></c:pieChart></c:plotArea></c:chart></c:chartSpace>`,
        );
    });
});

it('柱形系列保留内阴影声明，不补距离和方向', () => {
    const part =
        parseChartXml(`<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
 <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/>
 <c:spPr><a:effectLst><a:innerShdw blurRad="114300"><a:schemeClr val="accent1"/></a:innerShdw></a:effectLst></c:spPr>
 </c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`);
    expect(part.chart.plotArea.charts[0]?.ser[0]).toMatchObject({
        spPr: {
            effectLst: {
                innerShdw: {
                    blurRad: 114300,
                    dist: undefined,
                    dir: undefined,
                    color: { type: 'schemeClr', val: 'accent1' },
                },
                outerShdw: undefined,
            },
        },
    });
});

describe('图表组系列线', () => {
    const line =
        '<c:serLines><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="1255AA"/></a:solidFill></a:ln></c:spPr></c:serLines>';
    function read(kind: 'barChart' | 'ofPieChart', lines: string, strict = false) {
        const bar = kind === 'barChart';
        const part =
            parseChartXml(`<c:chartSpace xmlns:c="${strict ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}">
 <c:chart><c:plotArea><c:${kind}>${bar ? '<c:barDir val="col"/>' : '<c:ofPieType val="pie"/>'}
 <c:ser><c:idx val="0"/><c:order val="0"/></c:ser>
 ${bar ? '' : '<c:splitType val="pos"/><c:splitPos val="1"/>'}${lines}
 ${bar ? '<c:axId val="1"/><c:axId val="2"/>' : ''}</c:${kind}></c:plotArea></c:chart></c:chartSpace>`);
        const plot = part.chart.plotArea.charts[0];
        if (plot?.type !== kind) throw new Error('图表类型不符');
        return plot;
    }
    it.each(['barChart', 'ofPieChart'] as const)('%s 区分省略、空声明和样式并保留顺序', (kind) => {
        const control = read(kind, '');
        expect(control.serLines).toStrictEqual([]);
        const styled = read(kind, line);
        expect(styled.serLines).toMatchObject([
            {
                spPr: {
                    ln: {
                        w: 12700,
                        fill: { type: 'solidFill', color: { type: 'srgbClr', val: '1255AA' } },
                    },
                },
            },
        ]);
        expect({ ...styled, serLines: [] }).toStrictEqual(control);
        expect(read(kind, `<c:serLines/>${line}${line}`, true).serLines).toStrictEqual([
            { spPr: undefined },
            ...styled.serLines,
            ...styled.serLines,
        ]);
    });
    it.each(['<c:spPr/><c:spPr/>', '<c:ln/>', '<c:spPr><a:ln w="-1"/></c:spPr>'])(
        '拒绝非法系列线子项 %s',
        (content) => {
            expect(() => read('barChart', `<c:serLines>${content}</c:serLines>`)).toThrowError(
                expect.objectContaining({ code: 'INVALID_CHART' }),
            );
        },
    );
});

describe('系列负值填充', () => {
    const uri = '{6F2FDCE9-48DA-4B69-8628-5D25D57E5C99}';
    const ns = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart';
    const fill = (rgb: string) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
    const payload = (body: string) =>
        `<x:invertSolidFillFmt><x:spPr>${body}</x:spPr></x:invertSolidFillFmt>`;
    const ext = (body: string, id = uri) =>
        `<c:extLst><c:ext uri="other"/><c:ext uri="${id}">${body}</c:ext></c:extLst>`;
    function wrap(body: string, plot = 'barChart') {
        return `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:x="${ns}"><c:chart><c:plotArea><c:${plot}>
        ${plot.startsWith('bar') ? '<c:barDir val="col"/>' : ''}
        <c:ser><c:idx val="0"/><c:order val="0"/>${body}</c:ser>
        ${plot === 'pieChart' ? '' : '<c:axId val="1"/><c:axId val="2"/>'}
        </c:${plot}></c:plotArea></c:chart></c:chartSpace>`;
    }
    it.each(['barChart', 'bar3DChart', 'bubbleChart'])(
        '独立读取 %s 的反转开关、常规填充和负值填充',
        (plot) => {
            const body = `<c:spPr>${fill('336699')}</c:spPr><c:invertIfNegative val="1"/>`;
            const ser = parseChartXml(
                wrap(body + ext(payload(fill('CC2233')), uri.toLowerCase()), plot),
            ).chart.plotArea.charts[0]?.ser[0];
            expect(ser).toMatchObject({
                invertIfNegative: true,
                spPr: { fill: { color: { val: '336699' } } },
                extLst: [
                    { type: 'unknown', uri: 'other' },
                    {
                        type: 'invertSolidFillFmt',
                        uri: uri.toLowerCase(),
                        spPr: { fill: { type: 'solidFill', color: { val: 'CC2233' } } },
                    },
                ],
            });
            expect(
                parseChartXml(wrap(body, plot)).chart.plotArea.charts[0]?.ser[0]?.extLst,
            ).toEqual([]);
        },
    );
    it('其他系列、数据点和未知 URI 仍保留原节点', () => {
        const point = `<c:dPt><c:idx val="0"/>${ext('<x:other/>')}</c:dPt>`;
        const ser = parseChartXml(wrap(point + ext('<x:other/>'), 'pieChart')).chart.plotArea
            .charts[0]?.ser[0];
        expect(ser).toMatchObject({
            dPts: [{ extLst: [{ type: 'unknown' }, { type: 'unknown', uri }] }],
            extLst: [{ type: 'unknown' }, { type: 'unknown', uri }],
        });
        expect(
            parseChartXml(wrap(ext(payload(fill('FF9900')), 'other'))).chart.plotArea.charts[0]
                ?.ser[0]?.extLst[1]?.type,
        ).toBe('unknown');
    });
    it.each([
        '',
        '<x:other/>',
        '<x:invertSolidFillFmt/>',
        payload(''),
        payload('<a:noFill/>'),
        payload(fill('CC2233')) + payload(fill('FF9900')),
        payload(fill('CC2233')).replaceAll('x:spPr', 'c:spPr'),
    ])('拒绝非法负值填充 %s', (body) => expectChartError(wrap(ext(body))));
});

describe('系列的筛选标题', () => {
    const uri = '{02D57815-91ED-43cb-92C2-25804820EDAC}';
    const ns = 'http://schemas.microsoft.com/office/drawing/2012/chart';
    const ext = (xml: string) => `<c:ext uri="${uri}">${xml}</c:ext>`;
    const list = (body: string) => `<c:extLst>${body}</c:extLst>`;
    const formula = (v: string) =>
        list(ext(`<x:formulaRef><x:sqref>${v}</x:sqref></x:formulaRef>`));
    function chart(body: string, plot = 'barChart') {
        return `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:x="${ns}"><c:chart><c:plotArea><c:${plot}>${plot === 'barChart' ? '<c:barDir val="col"/>' : '<c:grouping val="standard"/>'}<c:ser><c:idx val="0"/><c:order val="0"/>${list(body)}</c:ser><c:axId val="1"/><c:axId val="2"/></c:${plot}></c:plotArea></c:chart></c:chartSpace>`;
    }
    const title = (body: string) =>
        `<x:filteredSeriesTitle><x:tx>${body}</x:tx></x:filteredSeriesTitle>`;
    const category = (body: string) =>
        `<x:filteredCategoryTitle><x:cat>${body}</x:cat></x:filteredCategoryTitle>`;
    const cache =
        '<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>#REF!</c:v></c:pt></c:strCache>';
    it.each(['barChart', 'lineChart'])(
        '按同一 URI 下的子元素区分 %s 标题并保留损坏的引用',
        (plot) => {
            const v = plot === 'barChart' ? '#REF!' : 'Data!#REF!';
            const xml =
                ext(title(`<c:strRef>${formula(v)}${cache}</c:strRef>`)) +
                ext(category(`<c:strRef>${formula('#REF!')}</c:strRef>`));
            const ser = parseChartXml(chart(xml, plot)).chart.plotArea.charts[0]?.ser[0];
            expect(ser).toMatchObject({
                tx: undefined,
                cat: undefined,
                extLst: [
                    {
                        type: 'filtering',
                        uri,
                        children: [
                            {
                                type: 'filteredSeriesTitle',
                                tx: {
                                    type: 'strRef',
                                    strRef: {
                                        f: undefined,
                                        extLst: [{ children: [{ type: 'formulaRef', sqref: v }] }],
                                        strCache: { pts: [{ idx: 0, v: '#REF!' }] },
                                    },
                                },
                            },
                        ],
                    },
                    {
                        type: 'filtering',
                        uri,
                        children: [
                            {
                                type: 'filteredCategoryTitle',
                                cat: {
                                    type: 'strRef',
                                    strRef: {
                                        strCache: undefined,
                                        extLst: [{ children: [{ sqref: '#REF!' }] }],
                                    },
                                },
                            },
                        ],
                    },
                ],
            });
        },
    );
    it('分类的字面量、普通与扩展引用并存，保留未知扩展子元素', () => {
        const body = [
            '<c:strLit/>',
            '<c:numLit/>',
            '<c:multiLvlStrRef><c:f>A</c:f><c:multiLvlStrCache/></c:multiLvlStrRef>',
            `<c:strRef><c:f>B</c:f>${cache}${list(ext('<x:other/><x:formulaRef><x:sqref> C </x:sqref></x:formulaRef>'))}</c:strRef>`,
        ]
            .map((v) => category(v))
            .join('');
        const value = parseChartXml(chart(ext(body).replaceAll(uri, uri.toUpperCase()))).chart
            .plotArea.charts[0]?.ser[0]?.extLst[0];
        expect(value).toMatchObject({
            uri: uri.toUpperCase(),
            children: [
                { cat: { type: 'strLit' } },
                { cat: { type: 'numLit' } },
                { cat: { multiLvlStrRef: { f: 'A', multiLvlStrCache: {} } } },
                {
                    cat: {
                        strRef: {
                            f: 'B',
                            extLst: [
                                {
                                    children: [
                                        { type: 'unknown' },
                                        { type: 'formulaRef', sqref: ' C ' },
                                    ],
                                },
                            ],
                        },
                    },
                },
            ],
        });
    });

    it('保留同一扩展中的其他载荷、字面量和普通引用', () => {
        const body = ext(
            `<x:datalabelsRange/>${title('<c:v>name</c:v>')}${category('<c:numRef><c:f>Data!$A$1</c:f></c:numRef>')}`,
        );
        const value = parseChartXml(chart(body)).chart.plotArea.charts[0]?.ser[0]?.extLst[0];
        expect(value).toMatchObject({
            children: [
                { type: 'unknown', node: { name: 'datalabelsRange' } },
                { type: 'filteredSeriesTitle', tx: { type: 'v', v: 'name' } },
                {
                    type: 'filteredCategoryTitle',
                    cat: { type: 'numRef', numRef: { f: 'Data!$A$1' } },
                },
            ],
        });
    });
    it.each([
        '<x:filteredSeriesTitle/>',
        title(''),
        title('<c:strRef/>'),
        title('<c:strRef><c:f/><c:extLst/><c:strCache/></c:strRef>'),
        category('<c:v/>'),
        title('<c:v/><c:v/>'),
        title(`<c:strRef>${list(ext('<x:formulaRef/>'))}</c:strRef>`),
        category('<c:strRef><c:f/><c:f/></c:strRef>'),
    ])('拒绝非法筛选标题 %s', (body) => expectChartError(chart(ext(body))));
});

describe('柱形图和条形图筛选系列', () => {
    const uri = '{02D57815-91ED-43cb-92C2-25804820EDAC}';
    const ext = (body: string) => `<c:extLst><c:ext uri="${uri}">${body}</c:ext></c:extLst>`;
    const formula = (f: string) => ext(`<x:formulaRef><x:sqref>${f}</x:sqref></x:formulaRef>`);
    const ids = '<c:idx val="2"/><c:order val="2"/>';
    const wrap = (body: string) =>
        `<x:filteredBarSeries><x:ser>${body}</x:ser></x:filteredBarSeries>`;
    function xml(body: string, plot = 'barChart', strict = false) {
        const p = strict ? 's' : 'c';
        return `<${p}:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:s="${DRAWINGML_CHART_STRICT_NS}" xmlns:x="http://schemas.microsoft.com/office/drawing/2012/chart"><${p}:chart><${p}:plotArea><${p}:${plot}><${p}:barDir val="col"/><${p}:ser><${p}:idx val="0"/><${p}:order val="0"/></${p}:ser><${p}:ser><${p}:idx val="1"/><${p}:order val="1"/></${p}:ser><${p}:axId val="1"/><${p}:axId val="2"/><${p}:extLst><${p}:ext uri="unknown"/><${p}:ext uri="${uri}">${body}</${p}:ext></${p}:extLst></${p}:${plot}></${p}:plotArea></${p}:chart></${p}:chartSpace>`;
    }
    it.each(['barChart', 'bar3DChart'])('保留 %s 筛选系列及同 URI 的其他子元素', (plot) => {
        const tx = `<c:tx><c:strRef>${formula('Report!$C$1')}<c:strCache><c:pt idx="0"><c:v>Forecast</c:v></c:pt></c:strCache></c:strRef></c:tx>`;
        const val = `<c:val><c:numRef>${formula('Report!$C$2:$C$3')}<c:numCache><c:pt idx="0"><c:v>50</c:v></c:pt><c:pt idx="1"><c:v>60</c:v></c:pt></c:numCache></c:numRef></c:val>`;
        const result = parseChartXml(xml(`<x:other/>${wrap(ids + tx + val)}`, plot)).chart.plotArea
            .charts[0];
        const control = parseChartXml(xml('', plot).replace(/<c:extLst>.*<\/c:extLst>/, '')).chart
            .plotArea.charts[0];
        expect(control).toMatchObject({ extLst: [] });
        expect(result?.ser).toStrictEqual(control?.ser);
        expect(result).toMatchObject({
            ser: [{ idx: 0 }, { idx: 1 }],
            extLst: [
                { type: 'unknown' },
                {
                    type: 'filtering',
                    uri,
                    children: [
                        { type: 'unknown', node: { name: 'other' } },
                        {
                            type: 'filteredBarSeries',
                            ser: {
                                idx: 2,
                                order: 2,
                                tx: {
                                    strRef: {
                                        extLst: [{ children: [{ sqref: 'Report!$C$1' }] }],
                                        strCache: { pts: [{ v: 'Forecast' }] },
                                    },
                                },
                                val: {
                                    numRef: {
                                        extLst: [{ children: [{ sqref: 'Report!$C$2:$C$3' }] }],
                                        numCache: { pts: [{ v: '50' }, { v: '60' }] },
                                    },
                                },
                            },
                        },
                    ],
                },
            ],
        });
    });
    it.each([false, true])('保留筛选系列的乱序诊断，Strict=%s', (strict) => {
        const part = parseChartXml(
            xml(
                wrap(`${ids}<c:val><c:numLit/></c:val><c:invertIfNegative val="0"/>`),
                'barChart',
                strict,
            ),
        );
        expect(part.diagnostics).toMatchObject([
            {
                code: 'OUT_OF_ORDER_ELEMENT',
                path: '/xl/charts/chart1.xml',
                element: 'invertIfNegative',
            },
        ]);
    });
    it('Strict 宿主内的扩展使用 Transitional 图表词汇', () => {
        const result = parseChartXml(
            xml(
                wrap(
                    `${ids}<c:tx><c:strRef><c:f>A</c:f></c:strRef></c:tx><c:cat><c:strLit/></c:cat><c:val><c:numLit/></c:val>`,
                ),
                'barChart',
                true,
            ),
        ).chart.plotArea.charts[0];
        expect(result).toMatchObject({
            extLst: [
                { type: 'unknown' },
                {
                    children: [
                        {
                            ser: {
                                tx: { strRef: { f: 'A' } },
                                cat: { type: 'strLit' },
                                val: { type: 'numLit' },
                            },
                        },
                    ],
                },
            ],
        });
    });
    it.each([
        '<x:filteredBarSeries/>',
        wrap(''),
        wrap(`${ids}<c:val><c:numRef><c:extLst/><c:numCache/></c:numRef></c:val>`),
        wrap(`${ids}<c:val><c:strLit/></c:val>`),
        '<x:filteredBarSeries><c:ser/></x:filteredBarSeries>',
        `<x:filteredBarSeries><x:ser>${ids}</x:ser><x:ser>${ids}</x:ser></x:filteredBarSeries>`,
    ])('拒绝非法筛选系列 %s', (body) => expectChartError(xml(body)));
});
describe('图表根的透视源扩展', () => {
    const uri = '{723bef56-08c2-4564-9609-f4cbc75e7e54}';
    const ns = 'http://schemas.microsoft.com/office/drawing/2012/chart';
    const options = '<x:pivotOptions><x:dropZoneFilter val="1"/></x:pivotOptions>';
    const source = (children: string) => `<x:pivotSource>${children}</x:pivotSource>`;
    const wrap = (children: string, direct = '', id = uri) =>
        `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:x="${ns}">${direct}<c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart><c:extLst><c:ext uri="${id}">${children}</c:ext></c:extLst></c:chartSpace>`;
    it.each(['c', 'x'])('保留 %s 子项的透视源、选项和直接源', (prefix) => {
        const child = source(
            `<${prefix}:name>[Book.xlsx]表1</${prefix}:name><${prefix}:fmtId val="0"/><${prefix}:extLst/><${prefix}:extLst><${prefix}:ext uri="more"><x:more/></${prefix}:ext></${prefix}:extLst>`,
        );
        const part = parseChartXml(
            wrap(
                child + options,
                '<c:pivotSource><c:name>Sheet!Other</c:name><c:fmtId val="1"/></c:pivotSource>',
            ),
        );
        expect(part.pivotSource).toEqual({ name: 'Sheet!Other', fmtId: 1 });
        expect(part.extLst).toMatchObject([
            {
                type: 'pivot',
                uri,
                children: [
                    {
                        type: 'pivotSource',
                        name: '[Book.xlsx]表1',
                        fmtId: 0,
                        extensionLists: [
                            [],
                            [{ type: 'unknown', uri: 'more', node: { name: 'ext' } }],
                        ],
                        childNamespace: prefix === 'c' ? DRAWINGML_CHART_NS : ns,
                    },
                    { type: 'unknown', node: { name: 'pivotOptions' } },
                ],
            },
        ]);
        expect(part.xmlDocument().findFirst('pivotSource', ns)?.rawStr()).toContain(
            '[Book.xlsx]表1',
        );
    });
    it('只有选项时不推断源，其他 URI 保留原节点', () => {
        const part = parseChartXml(wrap(options));
        expect(part.pivotSource).toBeUndefined();
        expect(part.extLst).toMatchObject([
            { type: 'pivot', children: [{ type: 'unknown', node: { name: 'pivotOptions' } }] },
        ]);
        expect(parseChartXml(wrap(source(''), '', 'other')).extLst[0]?.type).toBe('unknown');
    });
    it.each([
        '',
        '<x:name/>',
        '<x:fmtId val="0"/><x:name/>',
        '<x:name/><c:fmtId val="0"/>',
        '<x:name/><x:fmtId/>',
        '<x:name/><x:fmtId val="-1"/>',
        '<x:name/><x:name/><x:fmtId val="0"/>',
    ])('拒绝非法扩展源 %s', (body) => expectChartError(wrap(source(body))));
});
