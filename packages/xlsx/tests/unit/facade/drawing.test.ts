import {
    DRAWINGML_CHART_EX_NS,
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
} from '@ooxml-inspector/drawingml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import {
    FDrawingConnector,
    FDrawingContentPart,
    FDrawingGraphicFrame,
    FDrawingGroupShape,
    FDrawingPicture,
    FDrawingShape,
    openWorkbook,
} from '../../../src/index.js';
import { SLICER_NS, XDR_NS, XDR_STRICT_NS } from '../../../src/parts/drawing/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const CX1_NS = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex';
const CX2_NS = 'http://schemas.microsoft.com/office/drawing/2015/10/21/chartex';
const SLE15_NS = 'http://schemas.microsoft.com/office/drawing/2012/slicer';
const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main';
const CHART_EX_REL = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const CHART_STYLE_REL = 'http://schemas.microsoft.com/office/2011/relationships/chartStyle';
const CHART_STYLE_NS = 'http://schemas.microsoft.com/office/drawing/2012/chartStyle';

function zipFiles(files: Record<string, string | Uint8Array>): Uint8Array {
    const entries: Record<string, Uint8Array> = {};
    for (const [k, v] of Object.entries(files)) {
        entries[k] = typeof v === 'string' ? strToU8(v) : v;
    }
    return zipSync(entries);
}

function expectXlsxError(fn: () => unknown, code: string): void {
    try {
        fn();
        expect.unreachable(`expected XlsxError(${code})`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}

function expectChartError(fn: () => unknown): void {
    try {
        fn();
        expect.unreachable('expected DrawingMlError(INVALID_CHART)');
    } catch (err) {
        expect(err).toBeInstanceOf(DrawingMlError);
        expect((err as DrawingMlError).code).toBe('INVALID_CHART');
    }
}

const MINIMAL_CHART_XML = `<c:chartSpace xmlns:c="${DRAWINGML_CHART_NS}" xmlns:a="${DRAWINGML_MAIN_NS}">
    <c:chart>
        <c:plotArea>
            <c:barChart>
                <c:barDir val="col"/>
                <c:axId val="1"/><c:axId val="2"/>
            </c:barChart>
            <c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
            <c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
        </c:plotArea>
    </c:chart>
</c:chartSpace>`;

const MINIMAL_CHART_EX_XML = `<cx:chartSpace xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:a="${DRAWINGML_MAIN_NS}">
    <cx:chartData>
        <cx:data id="0">
            <cx:numDim type="val"><cx:lvl ptCount="1"><cx:pt idx="0">10</cx:pt></cx:lvl></cx:numDim>
        </cx:data>
    </cx:chartData>
    <cx:chart>
        <cx:plotArea>
            <cx:plotAreaRegion>
                <cx:series layoutId="waterfall"><cx:dataId val="0"/></cx:series>
            </cx:plotAreaRegion>
        </cx:plotArea>
    </cx:chart>
</cx:chartSpace>`;

const MINIMAL_CHART_STYLE_XML = `<cs:chartStyle xmlns:cs="${CHART_STYLE_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" id="366">
    <cs:axisTitle><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:axisTitle>
    <cs:categoryAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:categoryAxis>
    <cs:chartArea><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:chartArea>
    <cs:dataLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dataLabel>
    <cs:dataPoint><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dataPoint>
    <cs:dataPoint3D><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dataPoint3D>
    <cs:dataPointLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dataPointLine>
    <cs:dataPointMarker><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dataPointMarker>
    <cs:dataPointWireframe><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dataPointWireframe>
    <cs:dataTable><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dataTable>
    <cs:downBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:downBar>
    <cs:dropLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:dropLine>
    <cs:errorBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:errorBar>
    <cs:floor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:floor>
    <cs:gridlineMajor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:gridlineMajor>
    <cs:gridlineMinor><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:gridlineMinor>
    <cs:hiLoLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:hiLoLine>
    <cs:leaderLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:leaderLine>
    <cs:legend><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:legend>
    <cs:plotArea><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:plotArea>
    <cs:plotArea3D><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:plotArea3D>
    <cs:seriesAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:seriesAxis>
    <cs:seriesLine><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:seriesLine>
    <cs:title><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:title>
    <cs:trendline><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:trendline>
    <cs:trendlineLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:trendlineLabel>
    <cs:upBar><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:upBar>
    <cs:valueAxis><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:valueAxis>
    <cs:wall><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"/></cs:wall>
</cs:chartStyle>`;

function buildDrawingWorkbook(options: {
    drawingXml: string;
    drawingRels?: string;
    extraFiles?: Record<string, string | Uint8Array>;
    chartsheetDrawingXml?: string;
    chartsheetDrawingRels?: string;
    strict?: boolean;
}): Uint8Array {
    const smlNs = options.strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const relNs = options.strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const files: Record<string, string | Uint8Array> = {
        '[Content_Types].xml': `<Types xmlns="${CT_NS}">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Default Extension="png" ContentType="image/png"/>
        </Types>`,
        '_rels/.rels': `<Relationships xmlns="${REL_NS}">
            <Relationship Id="rId1" Type="${relNs}/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>`,
        'xl/workbook.xml': `<workbook xmlns="${smlNs}" xmlns:r="${relNs}">
            <sheets>
                <sheet name="Main" sheetId="1" r:id="rId1"/>
                <sheet name="Plain" sheetId="2" r:id="rId2"/>
                ${options.chartsheetDrawingXml ? '<sheet name="ChartTab" sheetId="3" r:id="rId3"/>' : ''}
            </sheets>
        </workbook>`,
        'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
            <Relationship Id="rId1" Type="${relNs}/worksheet" Target="worksheets/sheet1.xml"/>
            <Relationship Id="rId2" Type="${relNs}/worksheet" Target="worksheets/sheet2.xml"/>
            ${options.chartsheetDrawingXml ? `<Relationship Id="rId3" Type="${relNs}/chartsheet" Target="chartsheets/sheet1.xml"/>` : ''}
        </Relationships>`,
        'xl/worksheets/sheet1.xml': `<worksheet xmlns="${smlNs}" xmlns:r="${relNs}">
            <sheetData/>
            <drawing r:id="rIdDraw1"/>
        </worksheet>`,
        'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}">
            <Relationship Id="rIdDraw1" Type="${relNs}/drawing" Target="../drawings/drawing1.xml"/>
        </Relationships>`,
        'xl/worksheets/sheet2.xml': `<worksheet xmlns="${smlNs}"><sheetData/></worksheet>`,
        'xl/drawings/drawing1.xml': options.drawingXml,
        ...(options.drawingRels
            ? { 'xl/drawings/_rels/drawing1.xml.rels': options.drawingRels }
            : {}),
        ...(options.chartsheetDrawingXml
            ? {
                  'xl/chartsheets/sheet1.xml': `<chartsheet xmlns="${smlNs}" xmlns:r="${relNs}">
                      <sheetViews><sheetView workbookViewId="0"/></sheetViews>
                      <drawing r:id="rIdChartDraw"/>
                  </chartsheet>`,
                  'xl/chartsheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}">
                      <Relationship Id="rIdChartDraw" Type="${relNs}/drawing" Target="../drawings/drawing2.xml"/>
                  </Relationships>`,
                  'xl/drawings/drawing2.xml': options.chartsheetDrawingXml,
                  ...(options.chartsheetDrawingRels
                      ? { 'xl/drawings/_rels/drawing2.xml.rels': options.chartsheetDrawingRels }
                      : {}),
              }
            : {}),
        ...options.extraFiles,
    };
    return zipFiles(files);
}

describe('facade/drawing (FDrawingObject, FDrawingAnchor, MCE 展开与关系解引用)', () => {
    it('无绘图的工作表返回空数组并缓存结果', () => {
        const wb = openWorkbook(
            buildDrawingWorkbook({
                drawingXml: `<xdr:wsDr xmlns:xdr="${XDR_NS}"/>`,
            }),
        );
        const plain = wb.worksheet('Plain');
        expect(plain?.drawingObjects()).toEqual([]);
        expect(plain?.shapes()).toEqual([]);
        expect(plain?.pictures()).toEqual([]);
        expect(plain?.drawingObjects()).toBe(plain?.drawingObjects());
    });

    it('覆盖三类锚点默认值补全、六类对象、组合层级、文本与图片/图表/ChartEx/内容部件解引用', () => {
        const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);
        const customBytes = strToU8('<ink/>');
        const drawingXml = `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:c="${DRAWINGML_CHART_NS}" xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:r="${OFFICE_REL_NS}">
            <xdr:twoCellAnchor>
                <xdr:from><xdr:col>1</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from>
                <xdr:to><xdr:col>4</xdr:col><xdr:colOff>30</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>40</xdr:rowOff></xdr:to>
                <xdr:sp>
                    <xdr:nvSpPr><xdr:cNvPr id="2" name="NoteBox" hidden="1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
                    <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="50"/></a:xfrm></xdr:spPr>
                    <xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Line 1</a:t></a:r></a:p><a:p><a:r><a:t>Line 2</a:t></a:r></a:p></xdr:txBody>
                </xdr:sp>
                <xdr:clientData/>
            </xdr:twoCellAnchor>
            <xdr:oneCellAnchor>
                <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:ext cx="200" cy="100"/>
                <xdr:pic>
                    <xdr:nvPicPr><xdr:cNvPr id="3" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr>
                    <xdr:blipFill><a:blip r:embed="rIdImg" r:link="rIdExtImg"/></xdr:blipFill>
                    <xdr:spPr/>
                </xdr:pic>
                <xdr:clientData fLocksWithSheet="0" fPrintsWithSheet="0"/>
            </xdr:oneCellAnchor>
            <xdr:absoluteAnchor>
                <xdr:pos x="10" y="20"/>
                <xdr:ext cx="300" cy="150"/>
                <xdr:cxnSp>
                    <xdr:nvCxnSpPr><xdr:cNvPr id="4" name="Arrow"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
                    <xdr:spPr/>
                </xdr:cxnSp>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
            <xdr:twoCellAnchor editAs="oneCell">
                <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                <xdr:grpSp>
                    <xdr:nvGrpSpPr><xdr:cNvPr id="5" name="Group1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
                    <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/><a:chOff x="0" y="0"/><a:chExt cx="10" cy="10"/></a:xfrm></xdr:grpSpPr>
                    <xdr:sp>
                        <xdr:nvSpPr><xdr:cNvPr id="6" name="InnerShape"/><xdr:cNvSpPr/></xdr:nvSpPr>
                        <xdr:spPr/>
                    </xdr:sp>
                    <xdr:pic>
                        <xdr:nvPicPr><xdr:cNvPr id="7" name="InnerPic"/><xdr:cNvPicPr/></xdr:nvPicPr>
                        <xdr:blipFill><a:blip r:link="rIdIntImg"/></xdr:blipFill>
                        <xdr:spPr/>
                    </xdr:pic>
                </xdr:grpSp>
                <xdr:clientData/>
            </xdr:twoCellAnchor>
            <xdr:twoCellAnchor>
                <xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                <xdr:graphicFrame>
                    <xdr:nvGraphicFramePr><xdr:cNvPr id="8" name="Chart1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                    <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></xdr:xfrm>
                    <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic>
                </xdr:graphicFrame>
                <xdr:clientData/>
            </xdr:twoCellAnchor>
            <xdr:twoCellAnchor>
                <xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                <xdr:graphicFrame>
                    <xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="Waterfall1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                    <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></xdr:xfrm>
                    <a:graphic><a:graphicData uri="${DRAWINGML_CHART_EX_NS}"><cx:chart r:id="rIdChartEx"/></a:graphicData></a:graphic>
                </xdr:graphicFrame>
                <xdr:clientData/>
            </xdr:twoCellAnchor>
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/>
                <xdr:ext cx="50" cy="50"/>
                <xdr:contentPart r:id="rIdInk"/>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
        </xdr:wsDr>`;

        const drawingRels = `<Relationships xmlns="${REL_NS}">
            <Relationship Id="rIdImg" Type="${OFFICE_REL_NS}/image" Target="../media/image1.png"/>
            <Relationship Id="rIdIntImg" Type="${OFFICE_REL_NS}/image" Target="../media/image1.png"/>
            <Relationship Id="rIdExtImg" Type="${OFFICE_REL_NS}/image" Target="https://example.com/logo.png" TargetMode="External"/>
            <Relationship Id="rIdChart" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart1.xml"/>
            <Relationship Id="rIdChartEx" Type="${CHART_EX_REL}" Target="../charts/chartEx1.xml"/>
            <Relationship Id="rIdInk" Type="http://schemas.microsoft.com/office/2007/relationships/ink" Target="../ink/ink1.xml"/>
        </Relationships>`;

        const chartsheetDrawingXml = `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:c="${DRAWINGML_CHART_NS}" xmlns:r="${OFFICE_REL_NS}">
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="500" cy="300"/>
                <xdr:graphicFrame>
                    <xdr:nvGraphicFramePr><xdr:cNvPr id="10" name="SheetChart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                    <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="500" cy="300"/></xdr:xfrm>
                    <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart r:id="rIdCsChart"/></a:graphicData></a:graphic>
                </xdr:graphicFrame>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
        </xdr:wsDr>`;

        const wb = openWorkbook(
            buildDrawingWorkbook({
                drawingXml,
                drawingRels,
                chartsheetDrawingXml,
                chartsheetDrawingRels: `<Relationships xmlns="${REL_NS}">
                    <Relationship Id="rIdCsChart" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart1.xml"/>
                </Relationships>`,
                extraFiles: {
                    'xl/media/image1.png': pngBytes,
                    'xl/ink/ink1.xml': customBytes,
                    'xl/charts/chart1.xml': MINIMAL_CHART_XML,
                    'xl/charts/chartEx1.xml': MINIMAL_CHART_EX_XML,
                    'xl/charts/_rels/chartEx1.xml.rels': `<Relationships xmlns="${REL_NS}">
                        <Relationship Id="rIdStyle" Type="${CHART_STYLE_REL}" Target="style1.xml"/>
                    </Relationships>`,
                    'xl/charts/style1.xml': MINIMAL_CHART_STYLE_XML,
                },
            }),
        );

        const ws = wb.worksheet('Main');
        if (!ws) expect.fail('缺少 Main 工作表');
        const objects = ws.drawingObjects();
        expect(objects.map((o) => o.kind)).toEqual([
            'shape',
            'picture',
            'connector',
            'group',
            'graphicFrame',
            'graphicFrame',
            'contentPart',
        ]);
        // 顶层子集投影不拍平组合内部
        expect(ws.shapes().map((s) => s.name)).toEqual(['NoteBox']);
        expect(ws.pictures().map((p) => p.name)).toEqual(['Logo']);
        expect(ws.drawingObjects()).toBe(objects);
        expect(ws.shapes()).toBe(ws.shapes());
        expect(ws.pictures()).toBe(ws.pictures());

        const [shape, pic, cxn, grp, chartFrame, chartExFrame, contentPart] = objects;
        expect(shape).toBeInstanceOf(FDrawingShape);
        if (shape?.kind !== 'shape') expect.fail('expected shape');
        expect(shape.id).toBe(2);
        expect(shape.hidden).toBe(true);
        expect(shape.isTextBox).toBe(true);
        expect(shape.text()).toBe('Line 1\nLine 2');
        expect(shape.anchor).toMatchObject({
            type: 'twoCellAnchor',
            editAs: 'twoCell',
            from: { col: 1, colOff: 10, row: 2, rowOff: 20 },
            to: { col: 4, colOff: 30, row: 6, rowOff: 40 },
            clientData: { fLocksWithSheet: true, fPrintsWithSheet: true },
        });
        expect(shape.anchor?.partModel.type).toBe('twoCellAnchor');
        expect(shape.anchor?.clientData.partModel).toEqual({
            fLocksWithSheet: undefined,
            fPrintsWithSheet: undefined,
        });

        expect(pic).toBeInstanceOf(FDrawingPicture);
        if (pic?.kind !== 'picture') expect.fail('expected picture');
        expect(pic.hidden).toBe(false);
        expect(pic.anchor?.type).toBe('oneCellAnchor');
        expect(pic.anchor?.clientData).toMatchObject({
            fLocksWithSheet: false,
            fPrintsWithSheet: false,
        });
        expect(pic.imagePart()?.path).toBe('/xl/media/image1.png');
        expect(pic.imagePart()?.bytes()).toEqual(pngBytes);
        expect(pic.imageLink()).toBe('https://example.com/logo.png');

        expect(cxn).toBeInstanceOf(FDrawingConnector);
        if (cxn?.kind !== 'connector') expect.fail('expected connector');
        expect(cxn.anchor).toMatchObject({
            type: 'absoluteAnchor',
            pos: { x: 10, y: 20 },
            ext: { cx: 300, cy: 150 },
        });

        expect(grp).toBeInstanceOf(FDrawingGroupShape);
        if (grp?.kind !== 'group') expect.fail('expected group');
        expect(grp.anchor?.type === 'twoCellAnchor' ? grp.anchor.editAs : undefined).toBe(
            'oneCell',
        );
        const children = grp.children();
        expect(children).toBe(grp.children());
        expect(children.map((c) => c.kind)).toEqual(['shape', 'picture']);
        expect(children[0]?.anchor).toBeUndefined();
        expect(children[1]?.anchor).toBeUndefined();
        if (children[0]?.kind === 'shape') {
            expect(children[0].isTextBox).toBe(false);
            expect(children[0].text()).toBeUndefined();
        }
        if (children[1]?.kind === 'picture') {
            expect(children[1].imagePart()).toBeUndefined();
            expect(children[1].imageLink()).toBe('/xl/media/image1.png');
        }

        expect(chartFrame).toBeInstanceOf(FDrawingGraphicFrame);
        if (chartFrame?.kind !== 'graphicFrame') expect.fail('expected chart frame');
        expect(chartFrame.graphicUri).toBe(DRAWINGML_CHART_NS);
        expect(chartFrame.chartEx()).toBeUndefined();
        const chartPart = chartFrame.chart();
        expect(chartPart).toBeDefined();
        expect(chartPart).toBe(ws.parts.charts()[0]);

        expect(chartExFrame).toBeInstanceOf(FDrawingGraphicFrame);
        if (chartExFrame?.kind !== 'graphicFrame') expect.fail('expected chartEx frame');
        expect(chartExFrame.chart()).toBeUndefined();
        const chartExPart = chartExFrame.chartEx();
        expect(chartExPart).toBeDefined();
        expect(chartExPart).toBe(ws.parts.chartExs()[0]);
        if (chartExPart) {
            expect(wb.parts.chartStyle(chartExPart)?.id).toBe(366);
        }

        expect(contentPart).toBeInstanceOf(FDrawingContentPart);
        if (contentPart?.kind !== 'contentPart') expect.fail('expected contentPart');
        expect(contentPart.rId).toBe('rIdInk');
        expect(contentPart.targetPart().path).toBe('/xl/ink/ink1.xml');

        // Chartsheet 对称入口且复用工作簿图表缓存
        const cs = wb.chartsheet('ChartTab');
        if (!cs) expect.fail('缺少 ChartTab');
        expect(cs.shapes()).toEqual([]);
        expect(cs.pictures()).toEqual([]);
        const csObjects = cs.drawingObjects();
        expect(csObjects.map((o) => o.kind)).toEqual(['graphicFrame']);
        if (csObjects[0]?.kind === 'graphicFrame') {
            expect(csObjects[0].anchor?.type).toBe('absoluteAnchor');
            expect(csObjects[0].chart()).toBe(chartPart);
        }
    });

    it('按支持清单展开顶层锚点位、对象位与组合内 MCE，并在未命中分支损坏关系时保持隔离', () => {
        const drawingXml = `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:c="${DRAWINGML_CHART_NS}" xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:mc="${MC_NS}" xmlns:cx1="${CX1_NS}" xmlns:cx2="${CX2_NS}" xmlns:sle="${SLICER_NS}" xmlns:sle15="${SLE15_NS}" xmlns:a14="${A14_NS}" xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
            <!-- 1. 顶层锚点位 MCE：a14 命中 Choice -->
            <mc:AlternateContent>
                <mc:Choice Requires="a14">
                    <xdr:twoCellAnchor>
                        <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                        <xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="A14Checkbox"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                        <xdr:clientData/>
                    </xdr:twoCellAnchor>
                </mc:Choice>
                <mc:Fallback/>
            </mc:AlternateContent>
            <!-- 2. 顶层锚点位 MCE：未支持命名空间且无 Fallback 展开为空 -->
            <mc:AlternateContent>
                <mc:Choice Requires="asvg">
                    <xdr:absoluteAnchor>
                        <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Skipped"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                        <xdr:clientData/>
                    </xdr:absoluteAnchor>
                </mc:Choice>
            </mc:AlternateContent>
            <!-- 3. 对象位 MCE：cx2 命中 ChartEx，Fallback 中坏图表不影响生效分支 -->
            <xdr:twoCellAnchor>
                <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                <mc:AlternateContent>
                    <mc:Choice Requires="cx2">
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="FunnelChart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_EX_NS}"><cx:chart r:id="rIdGoodEx"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                    </mc:Choice>
                    <mc:Fallback>
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="30" name="BrokenFallback"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart r:id="rIdMissingChart"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                    </mc:Fallback>
                </mc:AlternateContent>
                <xdr:clientData/>
            </xdr:twoCellAnchor>
            <!-- 4. 对象位 MCE：多前缀要求全部命中（a14 + asvg 落回 Fallback），且 sle15 命中 Choice -->
            <xdr:twoCellAnchor>
                <xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                <mc:AlternateContent>
                    <mc:Choice Requires="a14 asvg">
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="4" name="PartialUnsupported"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Choice>
                    <mc:Choice Requires="sle15">
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="TableSlicer"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${SLICER_NS}"><sle:slicer name="Product"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                    </mc:Choice>
                    <mc:Fallback>
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="6" name="SlicerFallback"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Fallback>
                </mc:AlternateContent>
                <xdr:clientData/>
            </xdr:twoCellAnchor>
            <!-- 5. 组合内对象位 MCE 落回 Fallback -->
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="50" cy="50"/>
                <xdr:grpSp>
                    <xdr:nvGrpSpPr><xdr:cNvPr id="7" name="Grp"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
                    <xdr:grpSpPr/>
                    <mc:AlternateContent>
                        <mc:Choice Requires="asvg">
                            <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="8" name="SvgChoice"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                        </mc:Choice>
                        <mc:Fallback>
                            <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="9" name="GrpFallbackShape"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                        </mc:Fallback>
                    </mc:AlternateContent>
                </xdr:grpSp>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
        </xdr:wsDr>`;

        const wb = openWorkbook(
            buildDrawingWorkbook({
                drawingXml,
                drawingRels: `<Relationships xmlns="${REL_NS}">
                    <Relationship Id="rIdGoodEx" Type="${CHART_EX_REL}" Target="../charts/chartEx1.xml"/>
                </Relationships>`,
                extraFiles: {
                    'xl/charts/chartEx1.xml': MINIMAL_CHART_EX_XML,
                },
            }),
        );
        const ws = wb.worksheet('Main');
        if (!ws) expect.fail('缺少 Main');
        const objects = ws.drawingObjects();
        expect(objects.map((o) => (o.kind === 'contentPart' ? o.rId : o.name))).toEqual([
            'A14Checkbox',
            'FunnelChart',
            'TableSlicer',
            'Grp',
        ]);
        const funnel = objects[1];
        if (funnel?.kind !== 'graphicFrame') expect.fail('expected FunnelChart');
        expect(funnel.chartEx()?.chart?.plotArea.plotAreaRegion.series[0]?.layoutId).toBe(
            'waterfall',
        );
        // 文件级全分支收集仍会对 Fallback 中损坏的普通图表关系 fail-fast
        expectChartError(() => ws.parts.charts());

        const slicer = objects[2];
        if (slicer?.kind !== 'graphicFrame') expect.fail('expected TableSlicer');
        expect(slicer.partModel.graphic.slicers.map((s) => s.name)).toEqual(['Product']);

        const grp = objects[3];
        if (grp?.kind !== 'group') expect.fail('expected Grp');
        expect(grp.children().map((c) => (c.kind === 'contentPart' ? c.rId : c.name))).toEqual([
            'GrpFallbackShape',
        ]);
    });

    it.each([
        { variant: 'Transitional', strict: false, xdr: XDR_NS },
        { variant: 'Strict', strict: true, xdr: XDR_STRICT_NS },
    ])('$variant 绘图按顺序选择首个满足全部 ChartEx 2016 要求的分支', ({ strict, xdr }) => {
        const drawingXml = `<xdr:wsDr xmlns:xdr="${xdr}" xmlns:mc="${MC_NS}"
            xmlns:cxA="http://schemas.microsoft.com/office/drawing/2016/5/10/chartex"
            xmlns:cxB="http://schemas.microsoft.com/office/drawing/2016/5/13/chartex"
            xmlns:unknown="urn:unsupported:chart">
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <mc:AlternateContent>
                    <mc:Choice Requires="cxA unknown">
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Partial"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Choice>
                    <mc:Choice Requires="cxA cxB">
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="First"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Choice>
                    <mc:Choice Requires="xdr">
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Later"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Choice>
                </mc:AlternateContent>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
        </xdr:wsDr>`;
        const ws = openWorkbook(buildDrawingWorkbook({ drawingXml, strict })).worksheet('Main');
        expect(ws?.drawingObjects()).toMatchObject([{ kind: 'shape', id: 2 }]);
    });

    it('Strict 绘图仅匹配 Strict 宿主核心命名空间，不匹配 Transitional 宿主命名空间', () => {
        const drawingXml = `<xdr:wsDr xmlns:xdr="${XDR_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:mc="${MC_NS}" xmlns:xdrT="${XDR_NS}" xmlns:cS="${DRAWINGML_CHART_STRICT_NS}">
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <mc:AlternateContent>
                    <mc:Choice Requires="xdrT">
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="WrongTransitional"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Choice>
                    <mc:Choice Requires="cS">
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="MatchedStrict"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Choice>
                    <mc:Fallback>
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="StrictFallback"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    </mc:Fallback>
                </mc:AlternateContent>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
        </xdr:wsDr>`;

        const wb = openWorkbook(buildDrawingWorkbook({ drawingXml, strict: true }));
        const ws = wb.worksheet('Main');
        expect(ws?.shapes().map((s) => s.name)).toEqual(['MatchedStrict']);
    });

    it('按需解引用损坏关系时抛约定错误且不阻断其他对象的查询', () => {
        const drawingXml = `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:c="${DRAWINGML_CHART_NS}" xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:r="${OFFICE_REL_NS}">
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <xdr:pic>
                    <xdr:nvPicPr><xdr:cNvPr id="1" name="BadEmbedPic"/><xdr:cNvPicPr/></xdr:nvPicPr>
                    <xdr:blipFill><a:blip r:embed="rIdExtImg" r:link="rIdWrongType"/></xdr:blipFill>
                    <xdr:spPr/>
                </xdr:pic>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <xdr:pic>
                    <xdr:nvPicPr><xdr:cNvPr id="2" name="MissingTargetPic"/><xdr:cNvPicPr/></xdr:nvPicPr>
                    <xdr:blipFill><a:blip r:embed="rIdMissingImg"/></xdr:blipFill>
                    <xdr:spPr/>
                </xdr:pic>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <xdr:graphicFrame>
                    <xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="BadChart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                    <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                    <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart r:id="rIdMissingChart"/></a:graphicData></a:graphic>
                </xdr:graphicFrame>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <xdr:graphicFrame>
                    <xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="BadChartEx"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                    <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                    <a:graphic><a:graphicData uri="${DRAWINGML_CHART_EX_NS}"><cx:chart r:id="rIdMissingChartEx"/></a:graphicData></a:graphic>
                </xdr:graphicFrame>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <xdr:contentPart r:id="rIdExtImg"/>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
        </xdr:wsDr>`;

        const wb = openWorkbook(
            buildDrawingWorkbook({
                drawingXml,
                drawingRels: `<Relationships xmlns="${REL_NS}">
                    <Relationship Id="rIdExtImg" Type="${OFFICE_REL_NS}/image" Target="https://example.com/a.png" TargetMode="External"/>
                    <Relationship Id="rIdWrongType" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart1.xml"/>
                    <Relationship Id="rIdMissingImg" Type="${OFFICE_REL_NS}/image" Target="../media/missing.png"/>
                </Relationships>`,
            }),
        );
        const ws = wb.worksheet('Main');
        if (!ws) expect.fail('缺少 Main');
        // 展开对象列表本身不触发任何关系校验，且每个损坏引用重复调用均稳定抛错（失败不缓存）
        const [badPic, missingPic, badChart, badChartEx, badContent] = ws.drawingObjects();
        if (badPic?.kind !== 'picture' || missingPic?.kind !== 'picture')
            expect.fail('expected pic');
        for (let i = 0; i < 2; i++) {
            expectXlsxError(() => badPic.imagePart(), 'INVALID_DRAWING');
            expectXlsxError(() => badPic.imageLink(), 'INVALID_DRAWING');
            expectXlsxError(() => missingPic.imagePart(), 'INVALID_DRAWING');
        }

        if (badChart?.kind !== 'graphicFrame' || badChartEx?.kind !== 'graphicFrame') {
            expect.fail('expected graphicFrame');
        }
        for (let i = 0; i < 2; i++) {
            expectChartError(() => badChart.chart());
            expectChartError(() => badChartEx.chartEx());
        }

        if (badContent?.kind !== 'contentPart') expect.fail('expected contentPart');
        for (let i = 0; i < 2; i++) {
            expectXlsxError(() => badContent.targetPart(), 'INVALID_DRAWING');
        }
    });

    it('同类型图表的未命中分支损坏关系不影响生效分支单条解引用，且反向调用顺序复用同一图表缓存', () => {
        const drawingXml = `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:c="${DRAWINGML_CHART_NS}" xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:r="${OFFICE_REL_NS}" xmlns:mc="${MC_NS}" xmlns:cx1="${CX1_NS}">
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <mc:AlternateContent>
                    <mc:Choice Requires="c">
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="ValidStdChart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart r:id="rIdGoodStd"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                    </mc:Choice>
                    <mc:Fallback>
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="BrokenStdFallback"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart r:id="rIdBrokenStd"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                    </mc:Fallback>
                </mc:AlternateContent>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
            <xdr:absoluteAnchor>
                <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                <mc:AlternateContent>
                    <mc:Choice Requires="cx1">
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="ValidChartEx"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_EX_NS}"><cx:chart r:id="rIdGoodEx"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                    </mc:Choice>
                    <mc:Fallback>
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="BrokenChartExFallback"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_EX_NS}"><cx:chart r:id="rIdBrokenEx"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                    </mc:Fallback>
                </mc:AlternateContent>
                <xdr:clientData/>
            </xdr:absoluteAnchor>
        </xdr:wsDr>`;

        const wb = openWorkbook(
            buildDrawingWorkbook({
                drawingXml,
                drawingRels: `<Relationships xmlns="${REL_NS}">
                    <Relationship Id="rIdGoodStd" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart1.xml"/>
                    <Relationship Id="rIdGoodEx" Type="${CHART_EX_REL}" Target="../charts/chartEx1.xml"/>
                </Relationships>`,
                extraFiles: {
                    'xl/charts/chart1.xml': MINIMAL_CHART_XML,
                    'xl/charts/chartEx1.xml': MINIMAL_CHART_EX_XML,
                },
            }),
        );
        const ws = wb.worksheet('Main');
        if (!ws) expect.fail('缺少 Main');

        const [stdFrame, exFrame] = ws.drawingObjects();
        if (stdFrame?.kind !== 'graphicFrame' || exFrame?.kind !== 'graphicFrame') {
            expect.fail('expected two graphicFrames');
        }
        // 生效分支各自独立解引用成功，而同类型全分支收集对 Fallback 损坏关系 fail-fast
        expect(stdFrame.chart()?.path).toBe('/xl/charts/chart1.xml');
        expect(exFrame.chartEx()?.path).toBe('/xl/charts/chartEx1.xml');
        expectChartError(() => ws.parts.charts());
        expectChartError(() => ws.parts.chartExs());

        // 反向顺序：先经 parts.charts() / parts.chartExs() 加载，再经 Facade 读取复用同一实例
        const wb2 = openWorkbook(
            buildDrawingWorkbook({
                drawingXml: `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:c="${DRAWINGML_CHART_NS}" xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:r="${OFFICE_REL_NS}">
                    <xdr:absoluteAnchor>
                        <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="Std"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart r:id="rIdGoodStd"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                        <xdr:clientData/>
                    </xdr:absoluteAnchor>
                    <xdr:absoluteAnchor>
                        <xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                        <xdr:graphicFrame>
                            <xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Ex"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                            <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></xdr:xfrm>
                            <a:graphic><a:graphicData uri="${DRAWINGML_CHART_EX_NS}"><cx:chart r:id="rIdGoodEx"/></a:graphicData></a:graphic>
                        </xdr:graphicFrame>
                        <xdr:clientData/>
                    </xdr:absoluteAnchor>
                </xdr:wsDr>`,
                drawingRels: `<Relationships xmlns="${REL_NS}">
                    <Relationship Id="rIdGoodStd" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart1.xml"/>
                    <Relationship Id="rIdGoodEx" Type="${CHART_EX_REL}" Target="../charts/chartEx1.xml"/>
                </Relationships>`,
                extraFiles: {
                    'xl/charts/chart1.xml': MINIMAL_CHART_XML,
                    'xl/charts/chartEx1.xml': MINIMAL_CHART_EX_XML,
                },
            }),
        );
        const ws2 = wb2.worksheet('Main');
        if (!ws2) expect.fail('缺少 Main');
        const fromPartsStd = ws2.parts.charts()[0];
        const fromPartsEx = ws2.parts.chartExs()[0];
        const [fStd, fEx] = ws2.drawingObjects();
        if (fStd?.kind !== 'graphicFrame' || fEx?.kind !== 'graphicFrame') {
            expect.fail('expected graphicFrames');
        }
        expect(fStd.chart()).toBe(fromPartsStd);
        expect(fEx.chartEx()).toBe(fromPartsEx);
    });
});
