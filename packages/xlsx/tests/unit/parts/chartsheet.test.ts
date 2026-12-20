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
import { openWorkbook } from '../../../src/index.js';
import { parseChartsheetPart } from '../../../src/parts/chartsheet/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function makeChartsheetPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/chartsheets/sheet1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/chartsheets/sheet1.xml');
    if (part === undefined) {
        throw new Error('missing chartsheet part');
    }
    return part;
}

function expectChartsheetError(xml: string): void {
    try {
        parseChartsheetPart(makeChartsheetPart(xml));
        expect.unreachable(`expected INVALID_CHARTSHEET for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe('INVALID_CHARTSHEET');
    }
}

describe('parts/chartsheet (parseChartsheetPart & FWorkbook.chartsheets)', () => {
    it('faithfully parses ChartsheetPart (Transitional & Strict), preserving undefined and xmlDocument()', () => {
        const part = makeChartsheetPart(
            `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheetPr published="0" codeName="Chart1"><tabColor rgb="FF0080FF"/></sheetPr>
                <sheetViews><sheetView tabSelected="1" zoomScale="125" workbookViewId="0" zoomToFit="1"/></sheetViews>
                <sheetProtection password="ABCD" algorithmName="SHA-512" hashValue="AQID" saltValue="BAUG" spinCount="100000" content="1" objects="0"/>
                <pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
                <pageSetup paperSize="9" paperHeight="297mm" paperWidth="210mm" firstPageNumber="2" orientation="landscape" usePrinterDefaults="0" blackAndWhite="1" draft="1" useFirstPageNumber="1" horizontalDpi="300" verticalDpi="300" copies="2" r:id="rId9"/>
                <headerFooter differentFirst="1"><oddHeader>&amp;CTitle</oddHeader></headerFooter>
                <drawing r:id="rId1"/>
                <legacyDrawing r:id="rId2"/>
                <legacyDrawingHF r:id="rId3"/>
                <picture r:id="rId4"/>
                <extLst/>
            </chartsheet>`,
        );

        const parsed = parseChartsheetPart(part);
        expect(parsed.path).toBe('/xl/chartsheets/sheet1.xml');
        expect(parsed.rawPart).toBe(part);
        expect(parsed.sheetPr).toEqual({
            published: false,
            codeName: 'Chart1',
            tabColor: {
                auto: undefined,
                indexed: undefined,
                rgb: 'FF0080FF',
                theme: undefined,
                tint: undefined,
            },
        });
        expect(parsed.sheetViews).toEqual([
            { tabSelected: true, zoomScale: 125, workbookViewId: 0, zoomToFit: true, extLst: [] },
        ]);
        expect(parsed.sheetProtection).toEqual({
            password: 'ABCD',
            algorithmName: 'SHA-512',
            hashValue: 'AQID',
            saltValue: 'BAUG',
            spinCount: 100000,
            content: true,
            objects: false,
        });
        expect(parsed.pageMargins).toEqual({
            left: 0.5,
            right: 0.5,
            top: 0.75,
            bottom: 0.75,
            header: 0.3,
            footer: 0.3,
        });
        expect(parsed.pageSetup).toEqual({
            paperSize: 9,
            paperHeight: '297mm',
            paperWidth: '210mm',
            firstPageNumber: 2,
            orientation: 'landscape',
            usePrinterDefaults: false,
            blackAndWhite: true,
            draft: true,
            useFirstPageNumber: true,
            horizontalDpi: 300,
            verticalDpi: 300,
            copies: 2,
            rId: 'rId9',
        });
        expect(parsed.headerFooter).toMatchObject({
            differentFirst: true,
            oddHeader: '&CTitle',
            oddFooter: undefined,
        });
        expect(parsed.drawing).toEqual({ rId: 'rId1' });
        expect(parsed.legacyDrawing).toEqual({ rId: 'rId2' });
        expect(parsed.legacyDrawingHF).toEqual({ rId: 'rId3' });
        expect(parsed.picture).toEqual({ rId: 'rId4' });

        const doc = parsed.xmlDocument();
        expect(doc.root.name).toBe('chartsheet');
        expect(parsed.xmlDocument()).toBe(doc);

        const strictWb = openWorkbook(
            zipSync({
                '[Content_Types].xml': strToU8(
                    `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                ),
                '_rels/.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                ),
                'xl/workbook.xml': strToU8(
                    `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheets><sheet name="Chart1" sheetId="2" r:id="rId2"/></sheets></workbook>`,
                ),
                'xl/_rels/workbook.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId2" Type="${OFFICE_REL_STRICT_NS}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`,
                ),
                'xl/chartsheets/sheet1.xml': strToU8(
                    `<chartsheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
                ),
            }),
        );
        expect(strictWb.worksheets()).toEqual([]);
        const charts = strictWb.chartsheets();
        expect(charts).toHaveLength(1);
        expect(charts[0]?.parts.chartsheet.drawing).toEqual({ rId: 'rId1' });
        expect(strictWb.chartsheets()).toBe(charts);
    });

    it('fails fast on missing required blocks, bad order, Strict-disallowed legacy elements, and missing targets', () => {
        expectChartsheetError(`<notChartsheet xmlns="${SPREADSHEET_NS}"/>`);
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><drawing r:id="rId1"/></chartsheet>`,
        );
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>`,
        );
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetViews/><drawing r:id="rId1"/></chartsheet>`,
        );
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><drawing r:id="rId1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews></chartsheet>`,
        );
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/><legacyDrawing r:id="rId2"/></chartsheet>`,
        );
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetProtection password="ABCD"/><drawing r:id="rId1"/></chartsheet>`,
        );
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><pageSetup orientation=" landscape "/><drawing r:id="rId1"/></chartsheet>`,
        );
        expectChartsheetError(
            `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><pageSetup paperWidth=" 210mm "/><drawing r:id="rId1"/></chartsheet>`,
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
                    `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Chart1" sheetId="2" r:id="rId2"/></sheets></workbook>`,
                ),
                'xl/_rels/workbook.xml.rels': strToU8(
                    `<Relationships xmlns="${REL_NS}"><Relationship Id="rId2" Type="${OFFICE_REL_NS}/chartsheet" Target="chartsheets/missing.xml"/></Relationships>`,
                ),
            }),
        );
        expect(() => brokenWb.chartsheets()).toThrow(XlsxError);
    });
});

describe('图表工作表自定义视图', () => {
    const guid = '{12345678-1234-ABCD-ABCD-123456789ABC}';
    function parse(body: string) {
        const part = makeChartsheetPart(
            `<chartsheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews>${body}<drawing r:id="chart"/></chartsheet>`,
        );
        return parseChartsheetPart(part).customSheetViews;
    }
    it('区分省略与空容器，使用图表工作表页面设置', () => {
        expect(parse('')).toBeUndefined();
        expect(parse('<customSheetViews/>')).toEqual([]);
        expect(
            parse(
                `<customSheetViews><customSheetView guid="${guid}" state="hidden" zoomToFit="0" scale="400"><pageSetup orientation="portrait" r:id="rId5"/></customSheetView></customSheetViews>`,
            ),
        ).toMatchObject([
            {
                guid,
                zoomToFit: false,
                scale: 400,
                state: 'hidden',
                pageSetup: { orientation: 'portrait', rId: 'rId5' },
            },
        ]);
    });
    it.each([
        '<extLst/>',
        '<pane/>',
        '<headerFooter/><pageSetup/>',
        '<pageSetup/><pageSetup/>',
        '<pageMargins/>',
        '<pageSetup orientation="bad"/>',
    ])('拒绝非法图表工作表内容 %s', (body) => {
        expect(() =>
            parse(
                `<customSheetViews><customSheetView guid="${guid}">${body}</customSheetView></customSheetViews>`,
            ),
        ).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CHARTSHEET',
                path: '/xl/chartsheets/sheet1.xml',
            }),
        );
    });
    it.each([0, 9, 401, 4294967295])('保留图表工作表缩放声明 %i', (scale) => {
        const views = parse(
            `<customSheetViews><customSheetView guid="${guid}" scale="${scale}"/></customSheetViews>`,
        );
        expect(views?.[0]?.scale).toBe(scale);
    });
    it('拒绝图表工作表的负缩放值', () => {
        expect(() =>
            parse(
                `<customSheetViews><customSheetView guid="${guid}" scale="-1"/></customSheetViews>`,
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_CHARTSHEET' }));
    });
});
