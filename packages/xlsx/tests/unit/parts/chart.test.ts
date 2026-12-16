import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    DrawingMlError,
    XlsxError,
    drawingTextBodyToPlainText,
    openWorkbook,
} from '../../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const DML_MAIN_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const DML_CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

const MINIMAL_PIE_CHART = `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="${DML_CHART_NS}" xmlns:a="${DML_MAIN_NS}">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Pie Title</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea><c:pieChart><c:varyColors val="1"/></c:pieChart></c:plotArea>
  </c:chart>
</c:chartSpace>`;

describe('Sheet.chartParts & Workbook.drawingChartParts', () => {
    it('resolves worksheet, grouped-shape, and chartsheet charts with caching and ownership checks', () => {
        const wb = openWorkbook(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                ),
                '_rels/.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                ),
                'xl/workbook.xml': strToU8(
                    `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="NoDraw" sheetId="2" r:id="rId2"/><sheet name="Chart1" sheetId="3" r:id="rId3"/></sheets></workbook>`,
                ),
                'xl/_rels/workbook.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${OFFICE_REL_NS}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`,
                ),
                'xl/worksheets/sheet1.xml': strToU8(
                    `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetData/><drawing r:id="rId1"/></worksheet>`,
                ),
                'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
                ),
                'xl/worksheets/sheet2.xml': strToU8(
                    `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                ),
                'xl/chartsheets/sheet1.xml': strToU8(
                    `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
                ),
                'xl/chartsheets/_rels/sheet1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing2.xml"/></Relationships>`,
                ),
                'xl/drawings/drawing1.xml': strToU8(
                    `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DML_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="1" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="NestedChart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${DML_CHART_NS}"><c:chart xmlns:c="${DML_CHART_NS}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
                ),
                'xl/drawings/_rels/drawing1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart1.xml"/></Relationships>`,
                ),
                'xl/drawings/drawing2.xml': strToU8(
                    `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DML_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="CSChart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${DML_CHART_NS}"><c:chart xmlns:c="${DML_CHART_NS}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
                ),
                'xl/drawings/_rels/drawing2.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/chart" Target="../charts/chart1.xml"/></Relationships>`,
                ),
                'xl/charts/chart1.xml': strToU8(MINIMAL_PIE_CHART),
            }),
        );

        expect(wb.sheet('NoDraw')?.chartParts()).toEqual([]);

        const s1Charts = wb.sheet('S1')?.chartParts() ?? [];
        expect(s1Charts).toHaveLength(1);
        expect(wb.sheet('S1')?.chartParts()).toBe(s1Charts);
        const titleTx = s1Charts[0]?.chart.title?.tx;
        expect(titleTx?.type).toBe('rich');
        if (titleTx?.type === 'rich') {
            expect(drawingTextBodyToPlainText(titleTx.rich)).toBe('Pie Title');
        }

        const cs = wb.chartsheetParts()[0];
        expect(cs).toBeDefined();
        if (cs) {
            const csDrawing = wb.chartsheetDrawingPart(cs);
            const csCharts = wb.drawingChartParts(csDrawing);
            expect(csCharts).toHaveLength(1);
            // Same underlying chart1.xml part shares workbook-level ChartPart cache
            expect(csCharts[0]).toBe(s1Charts[0]);

            // Cross-workbook drawing must be rejected
            const otherWb = openWorkbook(
                zipSync({
                    '[Content_Types].xml': strToU8(
                        `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                    ),
                    '_rels/.rels': strToU8(
                        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                    ),
                    'xl/workbook.xml': strToU8(
                        `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
                    ),
                    'xl/_rels/workbook.xml.rels': strToU8(
                        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
                    ),
                    'xl/worksheets/sheet1.xml': strToU8(
                        `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                    ),
                }),
            );
            expect(() => otherWb.drawingChartParts(csDrawing)).toThrow(XlsxError);
        }
    });

    it('fails fast with DrawingMlError(INVALID_CHART) when chart relationship or target is missing', () => {
        const brokenWb = openWorkbook(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                ),
                '_rels/.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                ),
                'xl/workbook.xml': strToU8(
                    `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
                ),
                'xl/_rels/workbook.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
                ),
                'xl/worksheets/sheet1.xml': strToU8(
                    `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetData/><drawing r:id="rId1"/></worksheet>`,
                ),
                'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
                ),
                'xl/drawings/drawing1.xml': strToU8(
                    `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DML_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="C"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${DML_CHART_NS}"><c:chart xmlns:c="${DML_CHART_NS}" r:id="rId9"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
                ),
            }),
        );
        expect(() => brokenWb.sheet('S1')?.chartParts()).toThrow(DrawingMlError);
    });
});
