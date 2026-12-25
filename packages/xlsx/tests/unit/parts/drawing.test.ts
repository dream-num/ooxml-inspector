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
import { directAnchor } from '../../drawing-anchor.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XDR_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const XDR_STRICT_NS = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';

function makeDrawingPart(xml: string, relationships?: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/drawings/drawing1.xml': strToU8(xml),
        ...(relationships ? { 'xl/drawings/_rels/drawing1.xml.rels': strToU8(relationships) } : {}),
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
                        <xdr:nvGrpSpPr><xdr:cNvPr id="1" name="Group1"/><xdr:cNvGrpSpPr><a:grpSpLocks noUngrp="1"/></xdr:cNvGrpSpPr></xdr:nvGrpSpPr>
                        <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr>
                        <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>Inside Group</a:t></a:r></a:p></xdr:txBody></xdr:sp>
                        <xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Line"/><xdr:cNvCxnSpPr><a:stCxn id="2" idx="0"/><a:endCxn id="99" idx="7"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:prstGeom prst="line"/></xdr:spPr></xdr:cxnSp>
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
                expect(a0.object.cNvGrpSpPr.grpSpLocks?.noUngrp).toBe(true);
                expect(a0.object.children[1]).toMatchObject({
                    cNvCxnSpPr: { stCxn: { id: 2, idx: 0 }, endCxn: { id: 99, idx: 7 } },
                });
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
                    `<xdr:wsDr xmlns:xdr="${XDR_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="C"/><xdr:cNvGraphicFramePr><a:graphicFrameLocks noDrilldown="1"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${DRAWINGML_CHART_STRICT_NS}"><c:chart xmlns:c="${DRAWINGML_CHART_STRICT_NS}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
                ),
            }),
        );
        const wsDrawing = strictWb.worksheet('S1')?.parts.drawing();
        expect(wsDrawing?.anchors).toHaveLength(1);
        expect(directAnchor(wsDrawing?.anchors[0]).object).toMatchObject({
            cNvGraphicFramePr: { graphicFrameLocks: { noDrilldown: true } },
        });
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
        expect(directAnchor(picture('125%').anchors[0]).object).toMatchObject({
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

describe('绘图对象的兼容性分支', () => {
    const ns = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
    const slicerNs = 'http://schemas.microsoft.com/office/drawing/2010/slicer';
    const frame = (
        body: string,
        uri = ns,
    ) => `<d:graphicFrame><d:nvGraphicFramePr><d:cNvPr id="1" name="C"/><d:cNvGraphicFramePr/></d:nvGraphicFramePr><d:xfrm/>
        <a:graphic><a:graphicData uri="${uri}">${body}</a:graphicData></a:graphic></d:graphicFrame>`;
    const choice = (body: string) =>
        `<m:AlternateContent><m:Choice Requires="v">${body}</m:Choice></m:AlternateContent>`;
    const host = (xml: string, strict = false) =>
        `<d:wsDr xmlns:d="${strict ? XDR_STRICT_NS : XDR_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}"
        xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="${ns}" xmlns:s="${slicerNs}" xmlns:f="urn:future" xmlns:r="${OFFICE_REL_NS}">${xml}</d:wsDr>`;
    const anchor = (body: string) =>
        `<d:absoluteAnchor><d:pos x="0" y="0"/><d:ext cx="1" cy="1"/>${body}<d:clientData/></d:absoluteAnchor>`;
    const wrap = (xml: string, strict = false) => host(anchor(xml), strict);
    const direct = anchor(frame('<v:chart r:id="rId1"/>'));

    it.each([true, false])('保留顶层与对象分支、嵌套作用域和锚点顺序，Strict 宿主 %s', (strict) => {
        const content = `<m:AlternateContent>
          <m:Choice xmlns:v="urn:local" Requires="v  f v">${direct}${choice(anchor(choice(frame('<f:future/>'))))}</m:Choice>
          <m:Choice Requires="v"><f:other/></m:Choice><m:Fallback/>
        </m:AlternateContent>`;
        const xml = host(direct + content + direct, strict);
        const { anchors } = parseDrawingPart(makeDrawingPart(xml));
        expect(anchors).toMatchObject([
            { type: 'absoluteAnchor' },
            {
                type: 'alternateContent',
                choices: [
                    {
                        requires: 'v  f v',
                        requiresNamespaces: ['urn:local', 'urn:future', 'urn:local'],
                        anchors: [
                            { type: 'absoluteAnchor' },
                            {
                                type: 'alternateContent',
                                choices: [
                                    {
                                        requiresNamespaces: ['urn:local'],
                                        anchors: [
                                            {
                                                type: 'absoluteAnchor',
                                                object: {
                                                    type: 'alternateContent',
                                                    choices: [
                                                        { requiresNamespaces: ['urn:local'] },
                                                    ],
                                                },
                                            },
                                        ],
                                    },
                                ],
                                fallback: undefined,
                            },
                        ],
                    },
                    { requires: 'v', requiresNamespaces: [ns], anchors: [] },
                ],
                fallback: { anchors: [] },
            },
            { type: 'absoluteAnchor' },
        ]);
    });
    it.each([
        '<m:Choice Requires="unbound"/>',
        '<m:Choice Requires="v"><d:sp/></m:Choice>',
        '<m:Choice Requires="v"/><m:Fallback><d:oneCellAnchor/></m:Fallback>',
        '<m:Choice Requires="v"/><m:Fallback/><m:Choice Requires="v"/>',
        `${direct}<m:Choice Requires="v"/>`,
        '<m:Fallback/>',
    ])('拒绝顶层锚点分支的结构错误 %s', (body) => {
        expectDrawingError(host(`<m:AlternateContent>${body}</m:AlternateContent>`));
    });
    it('顶层和锚点内的分支共用 32 层上限', () => {
        const nest = (xml: string, length = 32) =>
            Array.from({ length }).reduce<string>((body) => choice(body), xml);
        expect(parseDrawingPart(makeDrawingPart(host(nest(direct)))).anchors).toHaveLength(1);
        expectDrawingError(host(nest(anchor(choice(frame('<f:future/>'))))));
        expectDrawingError(host(nest(choice(''))));
        expect(parseDrawingPart(makeDrawingPart(wrap(nest('')))).anchors).toHaveLength(1);
        expectDrawingError(wrap(nest(choice(''))));
        const group = anchor(
            '<d:grpSp><d:nvGrpSpPr><d:cNvPr id="1" name="G"/><d:cNvGrpSpPr/></d:nvGrpSpPr><d:grpSpPr/></d:grpSp>',
        );
        expect(parseDrawingPart(makeDrawingPart(host(nest(group, 31)))).anchors).toHaveLength(1);
        expectDrawingError(host(nest(group)));
    });
    it.each([true, false])('时间线扩展保留 DrawingML 子项且要求 URI，Strict=%s', (strict) => {
        const time = 'http://schemas.microsoft.com/office/drawing/2012/timeslicer';
        const xml = (attr: string) =>
            wrap(
                frame(
                    `<t:timeslicer xmlns:t="${time}" name="D"><t:extLst><a:ext ${attr}><f:item/></a:ext></t:extLst></t:timeslicer>`,
                    time,
                ),
                strict,
            );
        const obj = directAnchor(
            parseDrawingPart(makeDrawingPart(xml('uri="e"'))).anchors[0],
        ).object;
        if (obj?.type !== 'graphicFrame') expect.fail('缺少图框');
        expect(obj.graphic.timeSlicers[0]?.extLst[0]?.node.rawStr()).toContain('<f:item/>');
        expectDrawingError(xml(''));
    });
    function slicerFrame(body: string) {
        const xml = wrap(frame(body, slicerNs));
        const obj = directAnchor(parseDrawingPart(makeDrawingPart(xml)).anchors[0]).object;
        if (obj?.type !== 'graphicFrame') throw new Error('缺少图形框架');
        return obj.graphic;
    }
    it('按载荷命名空间读取视图名和未知扩展，保留原始空白与声明次序', () => {
        const graphic = slicerFrame(`<f:slicer/><s:slicer name=" A "><s:extLst>
            <a:ext uri="future"><f:payload/></a:ext>
        </s:extLst></s:slicer><s:slicer name=""/>`);
        expect(graphic.slicers).toMatchObject([
            { name: ' A ', extLst: [{ type: 'unknown', uri: 'future' }] },
            { name: '', extLst: [] },
        ]);
        expect(graphic.slicers[0]?.extLst[0]?.node.rawStr()).toContain('<f:payload/>');
        expect(slicerFrame('<f:slicer name="C"/>').slicers).toEqual([]);
    });
    it.each([
        '<s:slicer/>',
        '<s:slicer f:name="A"/>',
        '<s:slicer name="A"><s:extLst/><s:extLst/></s:slicer>',
        '<s:slicer name="A"><s:extLst><a:ext/></s:extLst></s:slicer>',
        '<s:slicer name="A"><s:other/></s:slicer>',
    ])('拒绝非法绘图切片器 %s', (body) => {
        expect(() => slicerFrame(body)).toThrow(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
            }),
        );
    });
    it.each([true, false])(
        '按命名空间和声明顺序保留多项选择、空回退与未知内容，Strict 宿主 %s',
        (strict) => {
            const xml = wrap(
                `<m:AlternateContent><m:Choice Requires="v  f"><f:graphicFrame/></m:Choice>
            <m:Choice Requires="v">${frame('<v:chart r:id="abc"/>')}</m:Choice><m:Fallback/></m:AlternateContent>`,
                strict,
            );
            const obj = directAnchor(parseDrawingPart(makeDrawingPart(xml)).anchors[0]).object;
            expect(obj).toMatchObject({
                type: 'alternateContent',
                choices: [
                    { requires: 'v  f', requiresNamespaces: [ns, 'urn:future'], objects: [] },
                    {
                        requires: 'v',
                        requiresNamespaces: [ns],
                        objects: [{ graphic: { chartExRId: 'abc' } }],
                    },
                ],
                fallback: { objects: [] },
            });
        },
    );
    it('单单元格锚点保留空选择并区分缺失的回退', () => {
        const xml = wrap(choice(''))
            .replaceAll('absoluteAnchor', 'oneCellAnchor')
            .replace(
                '<d:pos x="0" y="0"/>',
                '<d:from><d:col>0</d:col><d:colOff>0</d:colOff><d:row>1</d:row><d:rowOff>0</d:rowOff></d:from>',
            );
        expect(directAnchor(parseDrawingPart(makeDrawingPart(xml)).anchors[0]).object).toEqual({
            type: 'alternateContent',
            choices: [{ requires: 'v', requiresNamespaces: [ns], objects: [] }],
            fallback: undefined,
        });
    });
    it('组内保留嵌套选择，外来同名元素不会伪造图表引用', () => {
        const xml =
            wrap(`<d:grpSp><d:nvGrpSpPr><d:cNvPr id="1" name="G"/><d:cNvGrpSpPr/></d:nvGrpSpPr><d:grpSpPr/>
        ${choice(choice(frame('<f:chart r:id="abc"/>')))}</d:grpSp>`);
        const obj = directAnchor(parseDrawingPart(makeDrawingPart(xml)).anchors[0]).object;
        expect(obj).toMatchObject({
            children: [
                {
                    fallback: undefined,
                    choices: [
                        {
                            requiresNamespaces: [ns],
                            objects: [
                                {
                                    choices: [
                                        {
                                            requiresNamespaces: [ns],
                                            objects: [
                                                {
                                                    graphic: {
                                                        chartRId: undefined,
                                                        chartExRId: undefined,
                                                    },
                                                },
                                            ],
                                        },
                                    ],
                                },
                            ],
                        },
                    ],
                },
            ],
        });
    });
    it.each([
        '',
        '<m:Fallback/>',
        '<m:Choice/>',
        '<m:Choice Requires=" "/>',
        '<m:Choice Requires="ghost"/>',
        '<m:Choice Requires="v ghost"/>',
        '<m:Choice Requires="xmlns"/>',
        '<m:Choice Requires="v:bad"/>',
        '<m:Choice m:Requires="v"/>',
        '<m:Choice Requires="v" xml:lang="en"/>',
        '<m:Choice Requires="v"/><m:Fallback xml:space="preserve"/>',
        '<m:Choice Requires="v" other="1"/>',
        '<m:Choice Requires="v"/><m:Fallback/><m:Fallback/>',
        '<m:Choice Requires="v"/><m:Fallback/><m:Choice Requires="v"/>',
        '<m:AlternateContent/>',
        '<m:Choice Requires="v"/><m:Fallback Requires="v"/>',
        '<d:sp/><m:Choice Requires="v"/>',
    ])('拒绝非法分支 %s', (body) => {
        expectDrawingError(wrap(`<m:AlternateContent>${body}</m:AlternateContent>`));
    });
    it('拒绝 AlternateContent 自身上的非法属性、组内分支包裹 contentPart 及乱序分支', () => {
        expectDrawingError(
            wrap('<m:AlternateContent xml:lang="en"><m:Choice Requires="v"/></m:AlternateContent>'),
        );
        expectDrawingError(
            wrap(
                `<d:grpSp><d:nvGrpSpPr><d:cNvPr id="1" name="G"/><d:cNvGrpSpPr/></d:nvGrpSpPr><d:grpSpPr/>
                ${choice('<d:contentPart r:id="rId1"/>')}</d:grpSp>`,
            ),
        );
        expect(() =>
            parseDrawingPart(
                makeDrawingPart(
                    `<d:wsDr xmlns:d="${XDR_NS}" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="${ns}">
                    <d:absoluteAnchor>${choice('')}<d:pos x="0" y="0"/><d:ext cx="1" cy="1"/><d:clientData/></d:absoluteAnchor></d:wsDr>`,
                ),
            ),
        ).toThrowError(/<mc:AlternateContent>/);
    });
    it.each([
        '<v:chart/>',
        '<v:chart id="1"/>',
        '<v:chart r:id=" "/>',
        '<v:chart r:id="1"/><v:chart r:id="2"/>',
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="1"/><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="2"/>',
    ])('拒绝缺失或重复的图表引用 %s', (body) => {
        expectDrawingError(wrap(choice(frame(body))));
    });
    it('嵌套分支和组合图形共用深度限制', () => {
        let body = frame('<v:chart r:id="1"/>');
        for (let i = 0; i < 34; i++) body = choice(body);
        expectDrawingError(wrap(body));
    });
});

it('拒绝非法线端宽度并保留绘图路径和 DrawingMlError 原因', () => {
    const part = makeDrawingPart(`<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}">
        <xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
            <xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="1" name="Line"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
            <xdr:spPr><a:ln><a:tailEnd w="bad"/></a:ln></xdr:spPr></xdr:cxnSp>
            <xdr:clientData/>
        </xdr:absoluteAnchor></xdr:wsDr>`);
    expect(() => parseDrawingPart(part)).toThrowError(
        expect.objectContaining({
            code: 'INVALID_DRAWING',
            path: '/xl/drawings/drawing1.xml',
            cause: expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_DRAWING' }),
        }),
    );
});

describe('Strict 绘图样式', () => {
    const refs =
        '<xdr:style><a:lnRef idx="1"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></xdr:style>';

    function parse(style: string, object = 'sp') {
        const prefix = {
            sp: '<xdr:nvSpPr><xdr:cNvPr id="1" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr>',
            pic: '<xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="img"/></xdr:blipFill>',
            cxnSp: '<xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Line"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>',
        }[object];
        return directAnchor(
            parseDrawingPart(
                makeDrawingPart(
                    `<xdr:wsDr xmlns:xdr="${XDR_STRICT_NS}" xmlns:a="${DRAWINGML_MAIN_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                    <xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
                        <xdr:${object}>${prefix}<xdr:spPr/>${style}</xdr:${object}>
                        <xdr:clientData/>
                    </xdr:absoluteAnchor>
                </xdr:wsDr>`,
                ),
            ).anchors[0],
        ).object;
    }

    it.each(['sp', 'pic', 'cxnSp'])('在 %s 上区分省略和完整样式', (object) => {
        expect(parse('', object)).toMatchObject({ type: object, style: undefined });
        expect(parse(refs, object)).toMatchObject({ type: object, style: { lnRef: { idx: 1 } } });
    });

    it('拒绝空样式并保留错误链', () => {
        expect(() => parse('<xdr:style/>')).toThrowError(
            expect.objectContaining({
                code: 'INVALID_DRAWING',
                path: '/xl/drawings/drawing1.xml',
                cause: expect.objectContaining({ name: 'DrawingMlError', code: 'INVALID_DRAWING' }),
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
        expect(directAnchor(drawing(id).anchors[0]).object).toMatchObject({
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

it('分别从形状和各段文字定位同一绘图中的链接', () => {
    function anchor(id: number, link: string, text: string) {
        return `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="10" cy="10"/>
 <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" name="box${id}">${link}</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/>
 <xdr:txBody><a:bodyPr/><a:p>${text}</a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`;
    }
    const part = parseDrawingPart(
        makeDrawingPart(
            `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${DRAWINGML_MAIN_NS}" xmlns:r="${OFFICE_REL_NS}">
 ${anchor(1, '<a:hlinkClick r:id="rId1" tooltip="Detail 1"/>', '<a:r><a:t>Box</a:t></a:r>')}
 ${anchor(
     2,
     '',
     `<a:r><a:rPr><a:hlinkClick r:id="rId2" tooltip="Detail 2"/></a:rPr><a:t>North</a:t></a:r>
 <a:r><a:rPr/><a:t> / </a:t></a:r>
 <a:r><a:rPr><a:hlinkClick r:id="rId3" tooltip="Detail 3"/></a:rPr><a:t>South</a:t></a:r>`,
 )}
 </xdr:wsDr>`,
            `<Relationships xmlns="${REL_NS}">${[1, 2, 3].map((i) => `<Relationship Id="rId${i}" Type="${OFFICE_REL_NS}/hyperlink" Target="#Detail!B${i + 1}"/>`).join('')}</Relationships>`,
        ),
    );
    expect(directAnchor(part.anchors[0]).object).toMatchObject({
        cNvPr: { hlinkClick: { rId: 'rId1', tooltip: 'Detail 1' } },
    });
    const shape = directAnchor(part.anchors[1]).object;
    if (shape.type !== 'sp') throw new Error('expected shape');
    expect(shape.cNvPr.hlinkClick).toBeUndefined();
    expect(
        shape.txBody?.paragraphs[0]?.runs.map((run) => {
            const link = run.rPr?.hlinkClick;
            return [
                link?.rId,
                link?.tooltip,
                link?.rId && part.rawPart.relationship(link.rId)?.target,
            ];
        }),
    ).toEqual([
        ['rId2', 'Detail 2', '#Detail!B3'],
        [undefined, undefined, undefined],
        ['rId3', 'Detail 3', '#Detail!B4'],
    ]);
});
