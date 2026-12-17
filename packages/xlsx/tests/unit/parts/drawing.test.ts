import {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
} from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { drawingTextBodyToPlainText, openWorkbook } from '../../../src/index.js';
import { parseDrawingPart } from '../../../src/parts/drawing/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const XDR_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';

function makeDrawingPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/drawings/drawing1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/drawings/drawing1.xml');
    if (part === undefined) {
        throw new Error('missing drawing part');
    }
    return part;
}

function expectDrawingError(xml: string): void {
    try {
        parseDrawingPart(makeDrawingPart(xml));
        expect.unreachable(`expected INVALID_DRAWING for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe('INVALID_DRAWING');
    }
}

describe('parts/drawing (parseDrawingPart, FWorksheet.drawingPart, FChartsheet.drawingPart)', () => {
    it('faithfully parses twoCellAnchor, oneCellAnchor, absoluteAnchor and all 6 object choices (Transitional & Strict)', () => {
        const part = makeDrawingPart(
            `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}">
                <xdr:twoCellAnchor editAs="oneCell">
                    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from>
                    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>30</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>40</xdr:rowOff></xdr:to>
                    <xdr:grpSp>
                        <xdr:nvGrpSpPr><xdr:cNvPr id="1" name="Group1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
                        <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr>
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Inside Group</a:t></a:r></a:p></xdr:txBody></xdr:sp>
                        <xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Line"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:prstGeom prst="line"/></xdr:spPr></xdr:cxnSp>
                    </xdr:grpSp>
                    <xdr:clientData fLocksWithSheet="0" fPrintsWithSheet="1"/>
                </xdr:twoCellAnchor>
                <xdr:oneCellAnchor>
                    <xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                    <xdr:ext cx="500" cy="600"/>
                    <xdr:pic>
                        <xdr:nvPicPr><xdr:cNvPr id="4" name="Img" descr="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr>
                        <xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill>
                        <xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr>
                    </xdr:pic>
                    <xdr:clientData/>
                </xdr:oneCellAnchor>
                <xdr:absoluteAnchor>
                    <xdr:pos x="0" y="0"/>
                    <xdr:ext cx="1000" cy="2000"/>
                    <xdr:graphicFrame>
                        <xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Chart1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
                        <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
                        <a:graphic><a:graphicData uri="${DRAWINGML_CHART_NS}"><c:chart xmlns:c="${DRAWINGML_CHART_NS}" r:id="rId2"/></a:graphicData></a:graphic>
                    </xdr:graphicFrame>
                    <xdr:clientData/>
                </xdr:absoluteAnchor>
                <xdr:absoluteAnchor>
                    <xdr:pos x="10" y="20"/>
                    <xdr:ext cx="100" cy="100"/>
                    <xdr:contentPart r:id="rId3"/>
                    <xdr:clientData/>
                </xdr:absoluteAnchor>
            </xdr:wsDr>`,
        );

        const parsed = parseDrawingPart(part);
        expect(parsed.path).toBe('/xl/drawings/drawing1.xml');
        expect(parsed.anchors).toHaveLength(4);

        const a0 = parsed.anchors[0];
        expect(a0?.type).toBe('twoCellAnchor');
        if (a0?.type === 'twoCellAnchor') {
            expect(a0.editAs).toBe('oneCell');
            expect(a0.from).toEqual({ col: 0, colOff: 10, row: 1, rowOff: 20 });
            expect(a0.clientData).toEqual({ fLocksWithSheet: false, fPrintsWithSheet: true });
            expect(a0.object.type).toBe('grpSp');
            if (a0.object.type === 'grpSp') {
                expect(a0.object.children).toHaveLength(2);
                const sp = a0.object.children[0];
                expect(sp?.type).toBe('sp');
                if (sp?.type === 'sp' && sp.txBody) {
                    expect(drawingTextBodyToPlainText(sp.txBody)).toBe('Inside Group');
                }
            }
        }

        const a1 = parsed.anchors[1];
        expect(a1?.type).toBe('oneCellAnchor');
        if (a1?.type === 'oneCellAnchor') {
            expect(a1.ext).toEqual({ cx: 500, cy: 600 });
            expect(a1.object).toMatchObject({
                type: 'pic',
                cNvPr: { id: 4, name: 'Img', descr: 'Logo' },
                blipFill: { blip: { embed: 'rId1' } },
            });
        }

        const a2 = parsed.anchors[2];
        expect(a2?.type).toBe('absoluteAnchor');
        if (a2?.type === 'absoluteAnchor') {
            expect(a2.object).toMatchObject({
                type: 'graphicFrame',
                graphic: { uri: DRAWINGML_CHART_NS, chartRId: 'rId2' },
            });
        }

        const a3 = parsed.anchors[3];
        if (a3?.type === 'absoluteAnchor') {
            expect(a3.object).toEqual({ type: 'contentPart', rId: 'rId3' });
        }

        const doc = parsed.xmlDocument();
        expect(doc.root.name).toBe('wsDr');
        expect(parsed.xmlDocument()).toBe(doc);

        // Strict workbook with worksheet drawing + chartsheet drawing
        const strictWb = openWorkbook(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                ),
                '_rels/.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                ),
                'xl/workbook.xml': strToU8(
                    `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="C1" sheetId="2" r:id="rId2"/></sheets></workbook>`,
                ),
                'xl/_rels/workbook.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${OFFICE_REL_STRICT_NS}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`,
                ),
                'xl/worksheets/sheet1.xml': strToU8(
                    `<worksheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheetData/><drawing r:id="rId1"/></worksheet>`,
                ),
                'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
                ),
                'xl/chartsheets/sheet1.xml': strToU8(
                    `<chartsheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
                ),
                'xl/chartsheets/_rels/sheet1.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`,
                ),
                'xl/drawings/drawing1.xml': strToU8(
                    `<xdr:wsDr xmlns:xdr="${XDR_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="C"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${DRAWINGML_CHART_STRICT_NS}"><c:chart xmlns:c="${DRAWINGML_CHART_STRICT_NS}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
                ),
            }),
        );
        const wsDrawing = strictWb.worksheet('S1')?.parts.drawing();
        expect(wsDrawing?.anchors).toHaveLength(1);
        const cs = strictWb.chartsheet('C1');
        expect(cs).toBeDefined();
        if (cs) {
            const csDrawing = cs.parts.drawing();
            expect(csDrawing.anchors).toHaveLength(1);
            expect(cs.parts.drawing()).toBe(csDrawing);
            // Shares workbook-level DrawingPart cache when worksheet & chartsheet reference same drawing1.xml
            expect(csDrawing).toBe(wsDrawing);
        }
    });

    it('fails fast on malformed drawing XML, missing anchor parts, and broken relationships', () => {
        expectDrawingError(`<notWsDr xmlns="${XDR_NS}"/>`);
        expectDrawingError(`<xdr:wsDr xmlns:xdr="${XDR_NS}"><xdr:twoCellAnchor/></xdr:wsDr>`);
        expectDrawingError(
            `<xdr:wsDr xmlns:xdr="${XDR_NS}"><xdr:twoCellAnchor editAs="bad"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
        );
        expectDrawingError(
            `<xdr:wsDr xmlns:xdr="${XDR_NS}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="-1" cy="10"/><xdr:contentPart xmlns:r="${OFFICE_REL_NS}" r:id="rId1"/><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
        );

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
                    `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetData/><drawing r:id="rId9"/></worksheet>`,
                ),
            }),
        );
        expect(() => brokenWb.worksheet('S1')?.parts.drawing()).toThrow(XlsxError);
    });
});

describe('Strict 图片平铺宿主', () => {
    function picture(sx: string) {
        return parseDrawingPart(
            makeDrawingPart(
                `<xdr:wsDr xmlns:xdr="${XDR_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                <xdr:absoluteAnchor>
                    <xdr:pos x="0" y="0"/><xdr:ext cx="1000" cy="2000"/>
                    <xdr:pic>
                        <xdr:nvPicPr><xdr:cNvPr id="1" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr>
                        <xdr:blipFill><a:blip r:embed="img"/><a:tile sx="${sx}" tx="1mm"/></xdr:blipFill>
                        <xdr:spPr/>
                    </xdr:pic>
                    <xdr:clientData/>
                </xdr:absoluteAnchor>
            </xdr:wsDr>`,
            ),
        );
    }
    it('从 xdr:blipFill 读取 Strict a:tile', () => {
        expect(picture('125%').anchors[0]?.object).toMatchObject({
            type: 'pic',
            blipFill: { blip: { embed: 'img' }, tile: { sx: 125000, tx: '1mm' } },
        });
    });
    it('将平铺属性错误包装为带原始原因的 INVALID_DRAWING', () => {
        expect(() => picture('125000')).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({
                    code: 'INVALID_DRAWING',
                    path: '/xl/drawings/drawing1.xml',
                }),
            }),
        );
    });
});

describe('Strict 绘图的非视觉属性', () => {
    function drawing(id: string, link = '') {
        return parseDrawingPart(
            makeDrawingPart(
                `<xdr:wsDr xmlns:xdr="${XDR_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}"
                xmlns:v="http://schemas.microsoft.com/office/drawing/2014/main">
                <xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                    <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="box">
                        ${link}
                        <a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">
                            <v:creationId id="${id}"/>
                        </a:ext></a:extLst>
                    </xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
                    <xdr:clientData/>
                </xdr:absoluteAnchor>
            </xdr:wsDr>`,
            ),
        );
    }

    it('区分宿主数字编号和扩展 GUID', () => {
        const id = '{00000000-0008-0000-0000-000002000000}';
        expect(drawing(id).anchors[0]?.object).toMatchObject({
            cNvPr: { id: 3, extLst: [{ type: 'creationId', id }] },
        });
    });

    it('拒绝没有嵌入关系声明的链接声音并保留错误链', () => {
        const id = '{00000000-0008-0000-0000-000002000000}';
        expect(() => drawing(id, '<a:hlinkClick><a:snd/></a:hlinkClick>')).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ code: 'INVALID_DRAWING', name: 'DrawingMlError' }),
            }),
        );
    });

    it('拒绝非法创建标识并保留 DrawingMlError 原因', () => {
        expect(() => drawing('bad')).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ code: 'INVALID_DRAWING', name: 'DrawingMlError' }),
            }),
        );
    });
});
