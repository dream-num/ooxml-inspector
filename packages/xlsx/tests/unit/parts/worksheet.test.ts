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
import { parseWorksheetPart } from '../../../src/parts/worksheet/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

function makeWorksheetPart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/worksheets/sheet1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/worksheets/sheet1.xml');
    if (part === undefined) {
        throw new Error('missing worksheet part');
    }
    return part;
}

describe('parts/worksheet (parseWorksheetPart)', () => {
    it('faithfully streams dimension, sheetFormatPr, multi-<cols>, rows, cells, formulas, merges, and lazy xmlDocument()', () => {
        const part = makeWorksheetPart(
            `<worksheet xmlns="${SPREADSHEET_STRICT_NS}">
                <dimension ref="a1:d5"/>
                <sheetFormatPr baseColWidth="10" defaultRowHeight="15" customHeight="1"/>
                <cols><col min="1" max="1" width="12.5" customWidth="1"/></cols>
                <cols><col min="2" max="4" style="3" hidden="1" outlineLevel="2"/></cols>
                <sheetData>
                    <row r="1" spans="1:4" ht="24" customHeight="1" s="1" customFormat="1" ph="1">
                        <c r="A1" s="2" cm="1" vm="3" ph="1"><v>42.5</v></c>
                        <c r="B1" t="s"><v>0</v></c>
                        <c r="C1" t="str"><f t="shared" ref="C1:C2" si="0" ca="1">A1*2</f><v/></c>
                        <c r="D1" t="inlineStr"><is><r><t>Hi </t></r><r><rPr><b/></rPr><t>World_x000D_</t></r><rPh sb="0" eb="2"><t>skip</t></rPh></is></c>
                    </row>
                    <row>
                        <c><f t="shared" si="0"/></c>
                        <c r="B2" t="n" s="4"/>
                    </row>
                    <row r="5" hidden="1"/>
                </sheetData>
                <mergeCells count="2">
                    <mergeCell ref="A1:B1"/>
                    <mergeCell ref="C3:D4"/>
                </mergeCells>
                <extLst><ext uri="{ignored}"><unknown/></ext></extLst>
            </worksheet>`,
        );

        const ws = parseWorksheetPart(part);
        expect(ws.path).toBe('/xl/worksheets/sheet1.xml');
        expect(ws.rawPart).toBe(part);

        expect(ws.dimension).toEqual({
            ref: 'A1:D5',
            startRow: 1,
            startCol: 1,
            endRow: 5,
            endCol: 4,
        });

        // 省略的可选属性忠实保留 undefined
        expect(ws.sheetFormatPr).toEqual({
            baseColWidth: 10,
            defaultColWidth: undefined,
            defaultRowHeight: 15,
            customHeight: true,
            zeroHeight: undefined,
            outlineLevelRow: undefined,
            outlineLevelCol: undefined,
            thickTop: undefined,
            thickBottom: undefined,
        });

        expect(ws.cols).toEqual([
            {
                min: 1,
                max: 1,
                width: 12.5,
                style: undefined,
                hidden: undefined,
                bestFit: undefined,
                customWidth: true,
                outlineLevel: undefined,
                collapsed: undefined,
                phonetic: undefined,
            },
            {
                min: 2,
                max: 4,
                width: undefined,
                style: 3,
                hidden: true,
                bestFit: undefined,
                customWidth: undefined,
                outlineLevel: 2,
                collapsed: undefined,
                phonetic: undefined,
            },
        ]);

        expect(Array.from(ws.rows.keys())).toEqual([1, 2, 5]);
        const r1 = ws.rows.get(1);
        expect(r1).toMatchObject({
            row: 1,
            spans: '1:4',
            s: 1,
            customFormat: true,
            ht: 24,
            customHeight: true,
            hidden: undefined,
            outlineLevel: undefined,
            collapsed: undefined,
            thickTop: undefined,
            thickBot: undefined,
            ph: true,
        });

        expect(r1?.cells.get(1)).toEqual({
            ref: 'A1',
            row: 1,
            col: 1,
            t: undefined,
            s: 2,
            cm: 1,
            vm: 3,
            ph: true,
            v: '42.5',
            is: undefined,
            f: undefined,
        });
        expect(r1?.cells.get(2)).toMatchObject({ ref: 'B1', t: 's', v: '0' });
        expect(r1?.cells.get(3)).toEqual({
            ref: 'C1',
            row: 1,
            col: 3,
            t: 'str',
            s: undefined,
            cm: undefined,
            vm: undefined,
            ph: undefined,
            v: '',
            is: undefined,
            f: {
                t: 'shared',
                ref: 'C1:C2',
                si: 0,
                aca: undefined,
                ca: true,
                dt2D: undefined,
                dtr: undefined,
                del1: undefined,
                del2: undefined,
                r1: undefined,
                r2: undefined,
                text: 'A1*2',
            },
        });
        expect(r1?.cells.get(4)).toMatchObject({
            ref: 'D1',
            t: 'inlineStr',
            v: undefined,
            is: {
                t: undefined,
                r: [
                    { rPr: undefined, t: 'Hi ' },
                    { rPr: { b: true }, t: 'World\r' },
                ],
                rPh: [{ sb: 0, eb: 2, t: 'skip' }],
                phoneticPr: undefined,
            },
        });

        // 省略 row/@r 与 c/@r 时按顺序递增；无 <v> 时 v 为 undefined
        const r2 = ws.rows.get(2);
        expect(r2?.cells.get(1)).toMatchObject({
            ref: 'A2',
            row: 2,
            col: 1,
            v: undefined,
            f: { t: 'shared', si: 0, text: undefined },
        });
        expect(r2?.cells.get(2)).toMatchObject({ ref: 'B2', t: 'n', s: 4, v: undefined });

        const r5 = ws.rows.get(5);
        expect(r5?.hidden).toBe(true);
        expect(r5?.cells.size).toBe(0);

        expect(ws.mergeCells).toEqual([
            { ref: 'A1:B1', startRow: 1, startCol: 1, endRow: 1, endCol: 2 },
            { ref: 'C3:D4', startRow: 3, startCol: 3, endRow: 4, endCol: 4 },
        ]);

        const raw = ws.xmlDocument();
        expect(raw.root.name).toBe('worksheet');
        expect(ws.xmlDocument()).toBe(raw);
    });

    it('faithfully parses <sheetPr>, <sheetViews>, <pageMargins>, and <pageSetup>', () => {
        const ws = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                    <sheetPr filterMode="1" codeName="Sheet1" enableFormatConditionsCalculation="0">
                        <tabColor rgb="FFFF0000"/>
                        <outlinePr summaryBelow="0" summaryRight="1"/>
                        <pageSetUpPr fitToPage="1"/>
                    </sheetPr>
                    <sheetViews>
                        <sheetView workbookViewId="0" showGridLines="0" rightToLeft="1" tabSelected="1" view="pageLayout" topLeftCell="A1" zoomScale="125">
                            <pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>
                            <selection pane="bottomRight" activeCell="B3" activeCellId="0" sqref="B3:D5"/>
                        </sheetView>
                    </sheetViews>
                    <pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.25" footer="0.25"/>
                    <pageSetup paperSize="9" paperHeight="297mm" paperWidth="210mm" scale="80" fitToWidth="1" fitToHeight="2" pageOrder="overThenDown" orientation="landscape" blackAndWhite="1" cellComments="atEnd" errors="dash" horizontalDpi="300" verticalDpi="300" copies="2" r:id="rId9"/>
                </worksheet>`,
            ),
        );

        expect(ws.sheetPr).toEqual({
            syncHorizontal: undefined,
            syncVertical: undefined,
            syncRef: undefined,
            transitionEvaluation: undefined,
            transitionEntry: undefined,
            published: undefined,
            codeName: 'Sheet1',
            filterMode: true,
            enableFormatConditionsCalculation: false,
            tabColor: {
                auto: undefined,
                indexed: undefined,
                rgb: 'FFFF0000',
                theme: undefined,
                tint: undefined,
            },
            outlinePr: {
                applyStyles: undefined,
                summaryBelow: false,
                summaryRight: true,
                showOutlineSymbols: undefined,
            },
            pageSetUpPr: {
                autoPageBreaks: undefined,
                fitToPage: true,
            },
        });
        expect(ws.sheetViews).toEqual([
            {
                workbookViewId: 0,
                windowProtection: undefined,
                showFormulas: undefined,
                showGridLines: false,
                showRowColHeaders: undefined,
                showZeros: undefined,
                rightToLeft: true,
                tabSelected: true,
                showRuler: undefined,
                showOutlineSymbols: undefined,
                defaultGridColor: undefined,
                showWhiteSpace: undefined,
                view: 'pageLayout',
                topLeftCell: 'A1',
                colorId: undefined,
                zoomScale: 125,
                zoomScaleNormal: undefined,
                zoomScaleSheetLayoutView: undefined,
                zoomScalePageLayoutView: undefined,
                pane: {
                    xSplit: 1,
                    ySplit: 2,
                    topLeftCell: 'B3',
                    activePane: 'bottomRight',
                    state: 'frozen',
                },
                selections: [
                    {
                        pane: 'bottomRight',
                        activeCell: 'B3',
                        activeCellId: 0,
                        sqref: 'B3:D5',
                    },
                ],
            },
        ]);
        expect(ws.pageMargins).toEqual({
            left: 0.5,
            right: 0.5,
            top: 0.75,
            bottom: 0.75,
            header: 0.25,
            footer: 0.25,
        });
        expect(ws.pageSetup).toEqual({
            paperSize: 9,
            paperHeight: '297mm',
            paperWidth: '210mm',
            scale: 80,
            firstPageNumber: undefined,
            fitToWidth: 1,
            fitToHeight: 2,
            pageOrder: 'overThenDown',
            orientation: 'landscape',
            usePrinterDefaults: undefined,
            blackAndWhite: true,
            draft: undefined,
            cellComments: 'atEnd',
            useFirstPageNumber: undefined,
            errors: 'dash',
            horizontalDpi: 300,
            verticalDpi: 300,
            copies: 2,
            rId: 'rId9',
        });
    });

    it('faithfully parses <dataValidations>, <hyperlinks>, and <tableParts>', () => {
        const ws = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                    <dataValidations disablePrompts="1" xWindow="10" yWindow="20" count="2">
                        <dataValidation type="list" allowBlank="1" showDropDown="0" showInputMessage="1" showErrorMessage="1" errorStyle="stop" imeMode="off" errorTitle="Err_x0020_Title" error="Bad" promptTitle="Hint" prompt="Choose" sqref="A1:A10">
                            <formula1>"A,B,C"</formula1>
                        </dataValidation>
                        <dataValidation type="whole" operator="between" sqref="B1:B10">
                            <formula1>1</formula1>
                            <formula2>100</formula2>
                        </dataValidation>
                    </dataValidations>
                    <hyperlinks>
                        <hyperlink ref="d1" r:id="rId1" tooltip="Open_x0020_Docs"/>
                        <hyperlink ref="D2:E2" location="Main!A1" display="Jump"/>
                    </hyperlinks>
                    <tableParts count="2">
                        <tablePart r:id="rId2"/>
                        <tablePart r:id="rId3"/>
                    </tableParts>
                </worksheet>`,
            ),
        );

        expect(ws.dataValidations).toEqual({
            disablePrompts: true,
            xWindow: 10,
            yWindow: 20,
            dataValidations: [
                {
                    sqref: 'A1:A10',
                    type: 'list',
                    errorStyle: 'stop',
                    imeMode: 'off',
                    operator: undefined,
                    allowBlank: true,
                    showDropDown: false,
                    showInputMessage: true,
                    showErrorMessage: true,
                    errorTitle: 'Err Title',
                    error: 'Bad',
                    promptTitle: 'Hint',
                    prompt: 'Choose',
                    formula1: '"A,B,C"',
                    formula2: undefined,
                },
                {
                    sqref: 'B1:B10',
                    type: 'whole',
                    errorStyle: undefined,
                    imeMode: undefined,
                    operator: 'between',
                    allowBlank: undefined,
                    showDropDown: undefined,
                    showInputMessage: undefined,
                    showErrorMessage: undefined,
                    errorTitle: undefined,
                    error: undefined,
                    promptTitle: undefined,
                    prompt: undefined,
                    formula1: '1',
                    formula2: '100',
                },
            ],
        });
        expect(ws.hyperlinks).toEqual([
            {
                ref: 'D1',
                rId: 'rId1',
                location: undefined,
                tooltip: 'Open Docs',
                display: undefined,
            },
            {
                ref: 'D2:E2',
                rId: undefined,
                location: 'Main!A1',
                tooltip: undefined,
                display: 'Jump',
            },
        ]);
        expect(ws.tableParts).toEqual([{ rId: 'rId2' }, { rId: 'rId3' }]);
    });

    it('faithfully parses <autoFilter> (all filter types + sortState) and <conditionalFormatting>', () => {
        const ws = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_NS}">
                    <autoFilter ref="a1:f10">
                        <filterColumn colId="0" showButton="1">
                            <filters blank="1" calendarType="gregorian">
                                <filter val="Alpha_x0020_1"/>
                                <dateGroupItem year="2026" month="12" dateTimeGrouping="month"/>
                            </filters>
                        </filterColumn>
                        <filterColumn colId="1">
                            <customFilters and="1">
                                <customFilter operator="greaterThan" val="10"/>
                                <customFilter operator="lessThan" val="50"/>
                            </customFilters>
                        </filterColumn>
                        <filterColumn colId="2"><top10 top="0" percent="1" val="10" filterVal="5.5"/></filterColumn>
                        <filterColumn colId="3"><dynamicFilter type="aboveAverage" val="42.5" valIso="2026-12-16T00:00:00Z"/></filterColumn>
                        <filterColumn colId="4"><colorFilter dxfId="0" cellColor="0"/></filterColumn>
                        <filterColumn colId="5"><iconFilter iconSet="3TrafficLights1" iconId="2"/></filterColumn>
                        <sortState ref="A2:F10" caseSensitive="1" sortMethod="pinYin">
                            <sortCondition ref="B2:B10" descending="1" sortBy="value"/>
                        </sortState>
                    </autoFilter>
                    <conditionalFormatting sqref="B2:B10">
                        <cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="between">
                            <formula>10</formula>
                            <formula>20</formula>
                        </cfRule>
                        <cfRule type="colorScale" priority="2">
                            <colorScale>
                                <cfvo type="min"/>
                                <cfvo type="max"/>
                                <color rgb="FFF8696B"/>
                                <color rgb="FF63BE7B"/>
                            </colorScale>
                        </cfRule>
                    </conditionalFormatting>
                    <conditionalFormatting sqref="C2:C10 D2:D10">
                        <cfRule type="dataBar" priority="3">
                            <dataBar minLength="0" maxLength="100" showValue="0">
                                <cfvo type="min"/>
                                <cfvo type="max"/>
                                <color rgb="FF638EC6"/>
                            </dataBar>
                        </cfRule>
                        <cfRule type="iconSet" priority="4">
                            <iconSet iconSet="3Arrows" showValue="1" percent="1" reverse="1">
                                <cfvo type="percent" val="0"/>
                                <cfvo type="percent" val="33" gte="0"/>
                                <cfvo type="percent" val="67"/>
                            </iconSet>
                        </cfRule>
                    </conditionalFormatting>
                </worksheet>`,
            ),
        );

        expect(ws.autoFilter?.ref).toBe('A1:F10');
        expect(ws.autoFilter?.filterColumns).toHaveLength(6);
        expect(ws.autoFilter?.filterColumns[0]).toMatchObject({
            colId: 0,
            showButton: true,
            filters: {
                blank: true,
                calendarType: 'gregorian',
                filters: [{ val: 'Alpha 1' }],
                dateGroupItems: [{ year: 2026, month: 12, dateTimeGrouping: 'month' }],
            },
        });
        expect(ws.autoFilter?.filterColumns[1]?.customFilters).toEqual({
            and: true,
            customFilters: [
                { operator: 'greaterThan', val: '10' },
                { operator: 'lessThan', val: '50' },
            ],
        });
        expect(ws.autoFilter?.filterColumns[2]?.top10).toEqual({
            top: false,
            percent: true,
            val: 10,
            filterVal: 5.5,
        });
        expect(ws.autoFilter?.filterColumns[3]?.dynamicFilter).toMatchObject({
            type: 'aboveAverage',
            val: 42.5,
            valIso: '2026-12-16T00:00:00Z',
        });
        expect(ws.autoFilter?.filterColumns[4]?.colorFilter).toEqual({
            dxfId: 0,
            cellColor: false,
        });
        expect(ws.autoFilter?.filterColumns[5]?.iconFilter).toEqual({
            iconSet: '3TrafficLights1',
            iconId: 2,
        });
        expect(ws.autoFilter?.sortState).toMatchObject({
            ref: 'A2:F10',
            caseSensitive: true,
            sortMethod: 'pinYin',
            sortConditions: [{ ref: 'B2:B10', descending: true, sortBy: 'value' }],
        });

        expect(ws.conditionalFormattings).toHaveLength(2);
        expect(ws.conditionalFormattings[0]?.cfRules[0]).toMatchObject({
            type: 'cellIs',
            dxfId: 0,
            priority: 1,
            stopIfTrue: true,
            operator: 'between',
            formulas: ['10', '20'],
        });
        expect(ws.conditionalFormattings[0]?.cfRules[1]?.colorScale?.cfvos).toHaveLength(2);
        expect(ws.conditionalFormattings[0]?.cfRules[1]?.colorScale?.colors[0]?.rgb).toBe(
            'FFF8696B',
        );
        expect(ws.conditionalFormattings[1]?.cfRules[0]?.dataBar).toMatchObject({
            minLength: 0,
            maxLength: 100,
            showValue: false,
            color: { rgb: 'FF638EC6' },
        });
        expect(ws.conditionalFormattings[1]?.cfRules[1]?.iconSet).toMatchObject({
            iconSet: '3Arrows',
            showValue: true,
            percent: true,
            reverse: true,
            cfvos: [
                { type: 'percent', val: '0', gte: undefined },
                { type: 'percent', val: '33', gte: false },
                { type: 'percent', val: '67', gte: undefined },
            ],
        });
    });

    it('faithfully parses <sheetProtection> and <headerFooter>', () => {
        const ws = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_NS}">
                    <sheetProtection password="ABCD" algorithmName="SHA-512" hashValue="AAAA" saltValue="BBBB" spinCount="100000" sheet="1" objects="1" scenarios="1" formatCells="0" sort="0"/>
                    <headerFooter differentOddEven="1" differentFirst="1" scaleWithDoc="0" alignWithMargins="1">
                        <oddHeader>&amp;CHeader_x0020_1</oddHeader>
                        <oddFooter>&amp;RPage &amp;P</oddFooter>
                        <evenHeader>EvenH</evenHeader>
                        <evenFooter>EvenF</evenFooter>
                        <firstHeader>FirstH</firstHeader>
                        <firstFooter>FirstF</firstFooter>
                    </headerFooter>
                </worksheet>`,
            ),
        );

        expect(ws.sheetProtection).toMatchObject({
            password: 'ABCD',
            algorithmName: 'SHA-512',
            hashValue: 'AAAA',
            saltValue: 'BBBB',
            spinCount: 100000,
            sheet: true,
            objects: true,
            scenarios: true,
            formatCells: false,
            sort: false,
            deleteRows: undefined,
        });
        expect(ws.headerFooter).toEqual({
            differentOddEven: true,
            differentFirst: true,
            scaleWithDoc: false,
            alignWithMargins: true,
            oddHeader: '&CHeader 1',
            oddFooter: '&RPage &P',
            evenHeader: 'EvenH',
            evenFooter: 'EvenF',
            firstHeader: 'FirstH',
            firstFooter: 'FirstF',
        });
    });

    it('rejects malformed elements, duplicate singletons, and invalid attribute types', () => {
        expectError(`<notWorksheet xmlns="${SPREADSHEET_NS}"/>`, 'INVALID_WORKSHEET');
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dimension ref="A1"/><dimension ref="B2"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr defaultRowHeight="15"/><sheetFormatPr defaultRowHeight="16"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/><sheetData/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><mergeCells/><mergeCells/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dimension ref="C5:A1"/></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><mergeCells><mergeCell ref="bad"/></mergeCells></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr defaultRowHeight="0x10"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><cols><col min="3" max="2"/></cols></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1" t="unknown"/></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><v>1</v><v>2</v></c></row></sheetData></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f t="bad">1</f></c></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A2"><v>1</v></c></row></sheetData></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f t="array" ref="B5:A1">1</f></c></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f t="dataTable" r1="bad">1</f></c></row></sheetData></worksheet>`,
            'INVALID_CELL_VALUE',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetFormatPr defaultRowHeight="15" outlineLevelRow="8"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><cols><col min="1" max="1" outlineLevel="8"/></cols></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1" outlineLevel="8"/></sheetData></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetPr/><sheetPr/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetPr><outlinePr/><tabColor rgb="FFFF0000"/></sheetPr></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetPr><tabColor rgb="BAD"/></sheetPr></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetViews/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetViews><sheetView/></sheetViews></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetViews><sheetView workbookViewId="0"><pane/><pane/></sheetView></sheetViews></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetViews><sheetView workbookViewId="0"><selection/><pane/></sheetView></sheetViews></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetViews><sheetView workbookViewId="0"><selection/><selection/><selection/><selection/><selection/></sheetView></sheetViews></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetViews><sheetView workbookViewId="0"><pane state="bad"/></sheetView></sheetViews></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.3"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><pageSetup orientation="diagonal"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><pageSetup paperHeight="-10mm"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><pageSetup paperWidth="210"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dataValidations/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dataValidations count="-1"><dataValidation sqref="A1"/></dataValidations></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dataValidations><dataValidation type="list"/></dataValidations></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dataValidations><dataValidation sqref="A0"/></dataValidations></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dataValidations><dataValidation sqref="A1 B5:A1"/></dataValidations></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dataValidations><dataValidation sqref="A1" type="bogus"/></dataValidations></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><dataValidations><dataValidation sqref="A1"><formula2>2</formula2><formula1>1</formula1></dataValidation></dataValidations></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><hyperlinks/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><hyperlinks><hyperlink ref="bad"/></hyperlinks></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><tableParts count="bad"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><tableParts><tablePart/></tableParts></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><autoFilter/><autoFilter/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><autoFilter ref="bad"/></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><autoFilter><filterColumn colId="0"><filters/><top10 val="5"/></filterColumn></autoFilter></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><autoFilter><filterColumn colId="0"><customFilters/></filterColumn></autoFilter></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><autoFilter><filterColumn colId="0"><dynamicFilter type="today" valIso="not-a-date"/></filterColumn></autoFilter></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><conditionalFormatting sqref="A1"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><conditionalFormatting sqref="bad"><cfRule priority="1"/></conditionalFormatting></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><conditionalFormatting sqref="A1"><cfRule type="cellIs"/></conditionalFormatting></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><conditionalFormatting sqref="A1"><cfRule priority="1"><dataBar><cfvo type="min"/><color rgb="FF000000"/></dataBar></cfRule></conditionalFormatting></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetProtection/><sheetProtection/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetProtection password="123"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_STRICT_NS}"><sheetProtection password="ABCD"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetProtection hashValue="***"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetProtection hashValue="AB=="/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><sheetProtection saltValue="AAB="/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><headerFooter><oddFooter>F</oddFooter><oddHeader>H</oddHeader></headerFooter></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><protectedRanges/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_STRICT_NS}"><protectedRanges><protectedRange sqref="A1" name="R" password="ABCD"/></protectedRanges></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_STRICT_NS}"><protectedRanges><protectedRange sqref="A1" name="R" securityDescriptor="S"/></protectedRanges></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><protectedRanges><protectedRange sqref="bad" name="R"/></protectedRanges></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><protectedRanges><protectedRange sqref="A1" name="R" hashValue="AA&#xA0;AA"/></protectedRanges></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><ignoredErrors/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><ignoredErrors><ignoredError sqref="bad"/></ignoredErrors></worksheet>`,
            'INVALID_CELL_REF',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><printOptions gridLines="yes"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}"><rowBreaks count="-1"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><drawing/></worksheet>`,
            'INVALID_WORKSHEET',
        );
        expectError(
            `<worksheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><legacyDrawing r:id="rId1"/></worksheet>`,
            'INVALID_WORKSHEET',
        );
    });

    it('faithfully parses protectedRanges, top-level sortState, phoneticPr, printOptions, page breaks, ignoredErrors, and rel refs', () => {
        const ws = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                    <sheetData/>
                    <protectedRanges>
                        <protectedRange sqref="A1:B2 C3" name="Edit_x0020_Zone" password="12AB" securityDescriptor="D:(A;;GA;;;WD)" algorithmName="SHA-512" hashValue="AAAA" saltValue="" spinCount="1000">
                            <securityDescriptor>extra-sd</securityDescriptor>
                        </protectedRange>
                    </protectedRanges>
                    <sortState ref="A1:B10" caseSensitive="1"><sortCondition ref="A1:A10" descending="1"/></sortState>
                    <phoneticPr fontId="2" type="Hiragana" alignment="distributed"/>
                    <printOptions horizontalCentered="1" verticalCentered="0" headings="1" gridLines="1" gridLinesSet="0"/>
                    <rowBreaks count="1" manualBreakCount="1"><brk id="5" min="0" max="16383" man="1" pt="0"/></rowBreaks>
                    <colBreaks count="1"><brk id="2" man="1"/></colBreaks>
                    <ignoredErrors>
                        <ignoredError sqref="A1 A3:A5" evalError="1" numberStoredAsText="1" formulaRange="0"/>
                    </ignoredErrors>
                    <drawing r:id="rId1"/>
                    <legacyDrawing r:id="rId2"/>
                    <legacyDrawingHF r:id="rId3"/>
                    <picture r:id="rId4"/>
                </worksheet>`,
            ),
        );

        expect(ws.protectedRanges).toEqual([
            {
                sqref: 'A1:B2 C3',
                name: 'Edit Zone',
                password: '12AB',
                securityDescriptor: 'D:(A;;GA;;;WD)',
                securityDescriptors: ['extra-sd'],
                algorithmName: 'SHA-512',
                hashValue: 'AAAA',
                saltValue: '',
                spinCount: 1000,
            },
        ]);
        expect(ws.sortState).toEqual({
            ref: 'A1:B10',
            columnSort: undefined,
            caseSensitive: true,
            sortMethod: undefined,
            sortConditions: [
                {
                    ref: 'A1:A10',
                    descending: true,
                    sortBy: undefined,
                    customList: undefined,
                    dxfId: undefined,
                    iconSet: undefined,
                    iconId: undefined,
                },
            ],
        });
        expect(ws.phoneticPr).toEqual({
            fontId: 2,
            type: 'Hiragana',
            alignment: 'distributed',
        });
        expect(ws.printOptions).toEqual({
            horizontalCentered: true,
            verticalCentered: false,
            headings: true,
            gridLines: true,
            gridLinesSet: false,
        });
        expect(ws.rowBreaks).toEqual({
            count: 1,
            manualBreakCount: 1,
            brk: [{ id: 5, min: 0, max: 16383, man: true, pt: false }],
        });
        expect(ws.colBreaks).toEqual({
            count: 1,
            manualBreakCount: undefined,
            brk: [{ id: 2, min: undefined, max: undefined, man: true, pt: undefined }],
        });
        expect(ws.ignoredErrors).toEqual([
            {
                sqref: 'A1 A3:A5',
                evalError: true,
                twoDigitTextYear: undefined,
                numberStoredAsText: true,
                formula: undefined,
                formulaRange: false,
                unlockedFormula: undefined,
                emptyCellReference: undefined,
                listDataValidation: undefined,
                calculatedColumn: undefined,
            },
        ]);
        expect(ws.drawing).toEqual({ rId: 'rId1' });
        expect(ws.legacyDrawing).toEqual({ rId: 'rId2' });
        expect(ws.legacyDrawingHF).toEqual({ rId: 'rId3' });
        expect(ws.picture).toEqual({ rId: 'rId4' });
    });
});

function expectError(xml: string, code: string): void {
    try {
        parseWorksheetPart(makeWorksheetPart(xml));
        expect.unreachable(`expected ${code} for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}

describe('工作表 x14 迷你图', () => {
    const uri = '{05c60535-1f16-4fd2-b633-f4f36f0b64e0}';
    const uid = 'r:uid="{A1111111-2222-3333-4444-555555555555}"';
    const target = '<m:sqref>D1</m:sqref>';
    function list(body = target) {
        return `<x:sparklines><x:sparkline>${body}</x:sparkline></x:sparklines>`;
    }
    function group(attrs = '', children = list()) {
        return `<x:sparklineGroup ${attrs}>${children}</x:sparklineGroup>`;
    }
    function parse(body: string) {
        return parseExtension(`<x:sparklineGroups>${body}</x:sparklineGroups>`);
    }
    function parseExtension(payload: string) {
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_STRICT_NS}"
               xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
               xmlns:m="http://schemas.microsoft.com/office/excel/2006/main"
               xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2">
               <sheetData/><extLst>
                 <ext uri="${uri}">${payload}</ext>
                 <ext uri="other"><x:sparklineGroups/></ext>
               </extLst></worksheet>`,
            ),
        );
    }
    it('按 URI 和命名空间识别，保留显式默认值、单格区域和无源公式的目标', () => {
        const a = group(
            'type="line" markers="0" lineWeight="0.75" displayEmptyCellsAs="zero" minAxisType="individual"',
        );
        const b = group(
            'lineWeight="1584"',
            `<x:colorLow indexed="3"/>${list('<m:sqref>e1:e1</m:sqref>')}`,
        );
        expect(parse(a + b).extLst).toMatchObject([
            {
                type: 'sparklineGroups',
                uri,
                sparklineGroups: [
                    {
                        type: 'line',
                        markers: false,
                        lineWeight: 0.75,
                        minAxisType: 'individual',
                        displayEmptyCellsAs: 'zero',
                        colorSeries: undefined,
                        uid: undefined,
                        sparklines: [
                            {
                                f: undefined,
                                sqref: {
                                    text: 'D1',
                                    edited: undefined,
                                    split: undefined,
                                    adjusted: undefined,
                                    adjust: undefined,
                                },
                            },
                        ],
                    },
                    {
                        type: undefined,
                        markers: undefined,
                        lineWeight: 1584,
                        colorLow: { indexed: 3 },
                        sparklines: [{ f: undefined, sqref: { text: 'e1:e1' } }],
                    },
                ],
            },
            { type: 'unknown', uri: 'other' },
        ]);
    });
    it.each([
        '',
        `<x:sparklineGroups>${group()}</x:sparklineGroups>`.repeat(2),
        group(),
        '<m:sparklineGroups/>',
    ])('拒绝已知 URI 下缺失、重复或错误的扩展载荷 %#', (payload) => {
        expect(() => parseExtension(payload)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
    it('保留单格目标的原文和四个显式属性', () => {
        const ref = '<m:sqref edited="1" split="0" adjusted="true" adjust="true"> e1:e1 </m:sqref>';
        const ext = parse(group('', list(ref))).extLst[0];
        if (ext?.type !== 'sparklineGroups') throw new Error('missing sparkline groups');
        expect(ext.sparklineGroups[0]?.sparklines[0]?.sqref).toStrictEqual({
            text: ' e1:e1 ',
            edited: true,
            split: false,
            adjusted: true,
            adjust: true,
        });
    });
    it.each([
        'edited="yes"',
        'split="2"',
        'adjusted="x"',
        'adjust="no"',
        'adjusted="1"',
        'adjusted="true" adjust="0"',
    ])('拒绝非法目标属性 %s', (attrs) => {
        expect(() => parse(group('', list(`<m:sqref ${attrs}>E1</m:sqref>`)))).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
    it.each(['Trend!A1:B2', 'SeriesName'])(
        '保留日期轴和数据源公式 %s，引用语义留给 Facade',
        (f) => {
            const formula = `<m:f>${f}</m:f>`;
            const ext = parse(group('', formula + list(formula + target))).extLst[0];
            if (ext?.type !== 'sparklineGroups') throw new Error('missing sparkline groups');
            expect(ext.sparklineGroups[0]).toMatchObject({ f, sparklines: [{ f }] });
        },
    );
    it.each([
        '',
        '<m:sparklineGroup/>',
        group('', ''),
        group('', '<x:sparklines/>'),
        group('', '<x:sparklines><m:sparkline/></x:sparklines>'),
        group('', list('')),
        group('', list('<x:sqref>D1</x:sqref>')),
        group('', list(`${target}<m:f>A1</m:f>`)),
        group('', list(target.repeat(2))),
        group('', list('<m:f>A1</m:f>'.repeat(2) + target)),
        group('', list().repeat(2)),
        group('', `<x:colorSeries auto="0"/>${list()}`),
        group('', `<x:colorLow rgb="12"/>${list()}`),
        group('', `<x:colorLast/><x:colorFirst/>${list()}`),
        group('', `<x:colorLow/><x:colorLow/>${list()}`),
        group('', `<m:f>A1</m:f><x:colorAxis/>${list()}`),
        group('type="bar"'),
        group('markers="yes"'),
        group('lineWeight="-1"'),
        group('lineWeight="1584.1"'),
        group('lineWeight="NaN"'),
        group('maxAxisType="all"'),
        group('displayEmptyCellsAs="connect"'),
        group('manualMax="1"'),
        group('manualMin="0" minAxisType="group"'),
        group('r:uid="bad"'),
        group(uid) + group(),
        group() + group(uid),
        group(uid).repeat(2),
    ])('拒绝不合法的组、属性或子元素 %#', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
    it.each(['', 'A1:B1', 'A1:A2', 'A1 B1', 'B0'])('拒绝非单格目标 %s', (cellRef) => {
        expect(() => parse(group('', list(`<m:sqref>${cellRef}</m:sqref>`)))).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CELL_REF',
                path: '/xl/worksheets/sheet1.xml',
                cellRef,
            }),
        );
    });
});

describe('工作表 x14 数据验证扩展', () => {
    const uri = '{cce6a557-97bc-4b89-adb6-d9c93caab3df}';
    const formula = '<v:formula1><m:f>Sheet2!$A$1:$A$3</m:f></v:formula1>';
    const refs = '<m:sqref>B2 B4</m:sqref>';
    function extension(body: string, attributes = '', container = '') {
        return `<v:dataValidations ${container}><v:dataValidation ${attributes}>${body}</v:dataValidation></v:dataValidations>`;
    }
    function parse(payload: string) {
        return parseWorksheetPart(
            makeWorksheetPart(`<worksheet xmlns="${SPREADSHEET_STRICT_NS}"
            xmlns:v="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
            xmlns:m="http://schemas.microsoft.com/office/excel/2006/main"
            xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">
            <sheetData/><extLst><ext uri="other"><v:dataValidations/></ext>
            <ext uri="${uri}">${payload}</ext><ext/></extLst></worksheet>`),
        );
    }

    it('保留顺序、原始 URI、显式值、多区域、声明计数与未知扩展', () => {
        const part = parse(
            extension(
                formula + refs,
                'type="list" allowBlank="0" showDropDown="1" prompt="A_x000D_B" uid="other"',
                'disablePrompts="false" count="2" xWindow="0" yWindow="12"',
            ),
        );
        const [before, known, after] = part.extLst;
        if (before?.type !== 'unknown' || known?.type !== 'dataValidations')
            throw new Error('unexpected extension');
        expect(before.node.rawStr()).toContain('v:dataValidations');
        expect(after?.type).toBe('unknown');
        expect(known).toMatchObject({
            uri,
            disablePrompts: false,
            count: 2,
            xWindow: 0,
            yWindow: 12,
            dataValidations: [
                {
                    type: 'list',
                    allowBlank: false,
                    showDropDown: true,
                    showInputMessage: undefined,
                    uid: undefined,
                    prompt: 'A\rB',
                    sqref: { text: 'B2 B4' },
                    formula1: { f: 'Sheet2!$A$1:$A$3' },
                    formula2: undefined,
                },
            ],
        });
        expect(known).not.toHaveProperty('node');
        expect(part.dataValidations).toBeUndefined();
    });

    it('保留省略状态', () => {
        expect(parse(extension(refs)).extLst[1]).toMatchObject({
            count: undefined,
            disablePrompts: undefined,
            dataValidations: [
                {
                    type: undefined,
                    operator: undefined,
                    allowBlank: undefined,
                    formula1: undefined,
                    formula2: undefined,
                    sqref: { text: 'B2 B4' },
                },
            ],
        });
    });

    it('保留多区域的边界属性和公式原文，不解析引用', () => {
        const payload = `${formula.replace('Sheet2!$A$1:$A$3', 'Names_x005F_1')}<m:sqref edited="1" adjusted="true" adjust="1" split="false"> B2:B4 D5 </m:sqref>`;
        expect(parse(extension(payload, 'type="custom"')).extLst[1]).toMatchObject({
            dataValidations: [
                {
                    formula1: { f: 'Names_1' },
                    sqref: {
                        text: ' B2:B4 D5 ',
                        edited: true,
                        adjusted: true,
                        adjust: true,
                        split: false,
                    },
                },
            ],
        });
    });
    it('保留带引号的列表文本，不拼成公式', () => {
        const list =
            '<a:list xmlns:a="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac">"Red,Blue","Gold"</a:list>';
        expect(parse(extension(list + refs, 'type="list"')).extLst[1]).toMatchObject({
            dataValidations: [
                { list: '"Red,Blue","Gold"', formula1: undefined, formula2: undefined },
            ],
        });
        expect(() => parse(extension(list + formula + refs, 'type="list"'))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
    it('按声明的运算符检查公式个数，保留省略的属性', () => {
        const upper = '<v:formula2><m:f>Sheet2!A4</m:f></v:formula2>';
        expect(parse(extension(formula + upper + refs, 'type="decimal"')).extLst[1]).toMatchObject({
            dataValidations: [{ operator: undefined, formula2: { f: 'Sheet2!A4' } }],
        });
        expect(
            parse(extension(formula + refs, 'type="whole" operator="equal"')).extLst[1],
        ).toMatchObject({
            dataValidations: [{ operator: 'equal', formula2: undefined }],
        });
    });
    it.each([
        ['errorTitle', 32],
        ['promptTitle', 32],
        ['error', 225],
        ['prompt', 255],
    ] as const)('检查 %s 的解码后字符数', (name, limit) => {
        const value = `${'😀'.repeat(limit - 1)}_x0042_`;
        expect(() => parse(extension(refs, `${name}="${value}"`))).not.toThrow();
        expect(() => parse(extension(refs, `${name}="${value}C"`))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
    it.each([
        extension('<m:sqref adjusted="1">B2</m:sqref>'),
        extension('<m:sqref split="bad">B2</m:sqref>'),
        extension(refs, 'type="list"'),
        extension(formula + refs, 'type="none"'),
        extension(formula + refs, 'type="whole"'),
        extension(
            `${formula}<v:formula2><m:f>2</m:f></v:formula2>${refs}`,
            'type="date" operator="lessThan"',
        ),
        '',
        '<dataValidations/>',
        '<v:dataValidations/>',
        extension(refs) + extension(refs),
        extension(''),
        extension('<sqref>B2</sqref>'),
        extension('<m:sqref/>'),
        extension(refs + refs),
        extension(refs + formula),
        extension(formula + formula + refs),
        extension(`<v:formula2><m:f>1</m:f></v:formula2>${formula}${refs}`),
        extension(`<v:formula1/>${refs}`),
        extension(`<v:formula1><m:f/></v:formula1>${refs}`),
        extension(`<v:formula1><f>1</f></v:formula1>${refs}`),
        extension(`<v:formula1><m:f>1</m:f><m:f>2</m:f></v:formula1>${refs}`),
        extension(refs, 'type="bad"'),
        extension(refs, 'allowBlank="yes"'),
        extension(refs, 'r:uid="bad"'),
        extension(refs, '', 'count="-1"'),
    ])('拒绝非法扩展载荷 %s', (payload) => {
        expect(() => parse(payload)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });

    it('报告非法区域的原始文本', () => {
        expect(() => parse(extension('<m:sqref>B2 A0</m:sqref>'))).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', cellRef: 'B2 A0' }),
        );
    });
});

describe('工作表 x14 条件格式与数据条', () => {
    const id = '{DA7ABA51-AAAA-BBBB-0001-000000000001}';
    const min = '<x:cfvo type="autoMin"/>';
    const max = '<x:cfvo type="autoMax"/>';
    const idUri = '{b025f937-c7b1-47d3-b67f-a62eff666e3e}';
    const standard = `<conditionalFormatting sqref="B2"><cfRule type="dataBar" priority="1">
        <dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>
        <extLst><ext uri="other"><x:id>ignored</x:id></ext><ext uri="${idUri}"><x:id>${id}</x:id></ext></extLst>
        </cfRule></conditionalFormatting>`;
    function parse(body: string, base = '') {
        return parseWorksheetPart(
            makeWorksheetPart(`<worksheet xmlns="${SPREADSHEET_STRICT_NS}"
           xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
           xmlns:m="http://schemas.microsoft.com/office/excel/2006/main">
           <sheetData/>${base}<extLst><ext uri="{78C0D931-6437-407D-A8EE-F0AAD7539E65}">
           <x:conditionalFormattings><x:conditionalFormatting pivot="0">${body}</x:conditionalFormatting></x:conditionalFormattings>
           </ext><ext uri="other"><x:conditionalFormattings/></ext></extLst></worksheet>`),
        );
    }
    function rule(bar: string) {
        return `<x:cfRule type="dataBar" id="${id}">${bar}</x:cfRule>`;
    }

    it('保留阈值、显式颜色、混合规则顺序和不匹配的 GUID', () => {
        const other = '{11111111-AAAA-BBBB-0001-000000000001}';
        const sheet = parse(
            `${rule(`<x:dataBar border="1" gradient="false" direction="rightToLeft" negativeBarBorderColorSameAsPositive="0">
            ${min}${max}<x:borderColor rgb="FF333333"/><x:negativeFillColor rgb="FF880000"/>
            <x:negativeBorderColor rgb="FFFF0000"/><x:axisColor rgb="FF000000"/></x:dataBar>`)}
            <x:cfRule type="expression" priority="2" activePresent="1"><m:f>A1&gt;0</m:f></x:cfRule>
            <m:sqref edited="0">B2 B4</m:sqref>`,
            standard.replace(id, other),
        );
        const entries = sheet.conditionalFormattings[0]?.cfRules[0]?.extLst;
        expect(entries).toMatchObject([
            { type: 'unknown', uri: 'other' },
            { type: 'cfRuleId', uri: idUri, id: other },
        ]);
        const first = entries?.[0];
        if (first?.type !== 'unknown') throw new Error('missing unknown extension');
        expect(first.node.rawStr()).toContain('ignored');
        const [ext, unknown] = sheet.extLst;
        if (ext?.type !== 'conditionalFormattings') throw new Error('missing extension');
        expect(ext.conditionalFormattings).toMatchObject([
            {
                pivot: false,
                sqref: { text: 'B2 B4', edited: false },
                cfRules: [
                    {
                        id,
                        priority: undefined,
                        dataBar: {
                            cfvos: [
                                { type: 'autoMin', f: undefined },
                                { type: 'autoMax', f: undefined },
                            ],
                            gradient: false,
                            border: true,
                            direction: 'rightToLeft',
                            negativeBarBorderColorSameAsPositive: false,
                            borderColor: { rgb: 'FF333333' },
                            negativeFillColor: { rgb: 'FF880000' },
                            negativeBorderColor: { rgb: 'FFFF0000' },
                            axisColor: { rgb: 'FF000000' },
                            minLength: undefined,
                        },
                    },
                    {
                        id: undefined,
                        type: 'expression',
                        priority: 2,
                        activePresent: true,
                        f: ['A1>0'],
                        dataBar: undefined,
                    },
                ],
            },
        ]);
        expect(unknown?.type).toBe('unknown');
        expect(sheet.xmlDocument().root.rawStr()).toContain('ignored');
    });

    it('独立规则保留优先级、两条 xm:f、主题色和省略的区域', () => {
        const part =
            parse(`<x:cfRule type="dataBar" priority="3"><x:dataBar showValue="0" negativeBarColorSameAsPositive="1" axisPosition="none">
            <x:cfvo type="num"><m:f>-5</m:f></x:cfvo>
            <x:cfvo type="num"><m:f>10</m:f></x:cfvo>
            <x:fillColor theme="4" tint="-0.25"/></x:dataBar></x:cfRule>`);
        expect(part.extLst[0]).toMatchObject({
            conditionalFormattings: [
                {
                    sqref: undefined,
                    cfRules: [
                        {
                            priority: 3,
                            id: undefined,
                            dataBar: {
                                showValue: false,
                                cfvos: [{ f: '-5' }, { f: '10' }],
                                fillColor: { theme: 4, tint: -0.25 },
                            },
                        },
                    ],
                },
            ],
        });
    });

    describe('x14 内联差量格式', () => {
        const expression = (body: string, priority = 1) =>
            `<x:cfRule type="expression" id="${id}" priority="${priority}"><m:f>B1&gt;0</m:f>${body}</x:cfRule>`;
        it('区分空 dxf 与省略，保留同一标识的多条规则和子扩展原文', () => {
            const sheet = parse(`${expression('')}${expression('<x:dxf/>', 2)}
                ${expression('<x:dxf><font><b val="0"/></font><numFmt numFmtId="172" formatCode="0_x002E_0"/><extLst><ext uri="extra"/></extLst></x:dxf><x:extLst><ext uri="rule"/></x:extLst>', 3)}
                <m:sqref>B1:B5</m:sqref>`);
            const ext = sheet.extLst[0];
            if (ext?.type !== 'conditionalFormattings') throw new Error('缺少条件格式扩展');
            const rules = ext.conditionalFormattings[0]?.cfRules;
            expect(rules).toHaveLength(3);
            expect(rules?.[0]?.dxf).toBeUndefined();
            expect(rules?.[1]?.dxf).toStrictEqual({
                font: undefined,
                numFmt: undefined,
                fill: undefined,
                alignment: undefined,
                border: undefined,
                protection: undefined,
            });
            expect(rules?.[2]).toMatchObject({
                id,
                priority: 3,
                dxf: {
                    font: { b: false, i: undefined },
                    numFmt: { numFmtId: 172, formatCode: '0.0' },
                },
            });
            expect(rules?.[2]?.extLst).toMatchObject([{ type: 'unknown', uri: 'rule' }]);
            expect(sheet.xmlDocument().root.rawStr()).toContain('uri="extra"');
        });
        it('无样式表时直接读取 SpreadsheetML 子元素', () => {
            const body = `<x:dxf>
                <fill><patternFill patternType="solid"><fgColor theme="3"/></patternFill></fill>
                <alignment horizontal="right" wrapText="false"/>
                <border><left style="dotted"><color indexed="5"/></left></border>
                <protection locked="1" hidden="0"/>
            </x:dxf>`;
            const ext = parse(expression(body)).extLst[0];
            if (ext?.type !== 'conditionalFormattings') throw new Error('缺少条件格式扩展');
            expect(ext.conditionalFormattings[0]?.cfRules[0]?.dxf).toMatchObject({
                fill: { patternFill: { patternType: 'solid', fgColor: { theme: 3 } } },
                alignment: { horizontal: 'right', wrapText: false },
                border: { left: { style: 'dotted', color: { indexed: 5 } } },
                protection: { locked: true, hidden: false },
            });
        });
        it.each([
            '<font/><font/>',
            '<protection/><font/>',
            '<extLst/><border/>',
            '<x:font/>',
            '<notAStyle/>',
            '<font><color rgb="FFF"/></font>',
            '<numFmt numFmtId="5"/>',
            '<fill><patternFill patternType="bad"/></fill>',
            '<alignment horizontal="wrong"/>',
            '<border><bottom style="bad"/></border>',
            '<protection hidden="no"/>',
        ])('内联样式错误保留工作表路径与原始原因 %s', (body) => {
            expect(() => parse(expression(`<x:dxf>${body}</x:dxf>`))).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_WORKSHEET',
                    path: '/xl/worksheets/sheet1.xml',
                    cause: expect.objectContaining({ code: 'INVALID_STYLES' }),
                }),
            );
        });
        it.each([
            expression('<dxf/>'),
            '<x:cfRule type="expression"><m:f>A1</m:f><x:dxf/></x:cfRule>',
            '<x:cfRule type="colorScale" priority="1"><x:dxf/></x:cfRule>',
            '<x:cfRule type="iconSet" priority="1"><x:dxf/></x:cfRule>',
            expression('<x:colorScale/><x:dxf/>'),
            expression('<x:iconSet/><x:dxf/>'),
            expression('<x:dxf/><x:dxf/>'),
            expression('<x:extLst/><x:dxf/>'),
            rule(
                `<x:dataBar negativeBarColorSameAsPositive="1" axisPosition="none">${min}${max}</x:dataBar><x:dxf/>`,
            ),
            '<x:cfRule priority="1" type="dataBar"><x:dataBar negativeBarColorSameAsPositive="1" axisPosition="none"><x:cfvo type="min"/><x:cfvo type="max"/><x:fillColor rgb="FF123456"/></x:dataBar><x:dxf/></x:cfRule>',
            '<x:cfRule priority="1" type="colorScale"><x:colorScale><x:cfvo type="min"/><x:cfvo type="max"/><x:color/><x:color/></x:colorScale><x:dxf/></x:cfRule>',
            `<x:cfRule priority="1" type="iconSet"><x:iconSet>${'<x:cfvo type="percent"/>'.repeat(3)}</x:iconSet><x:dxf/></x:cfRule>`,
        ])('拒绝内联差量格式位置冲突 %s', (body) => {
            expect(() => parse(body)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
            );
        });
    });

    describe('x14 色阶', () => {
        const low = '<x:cfvo type="min"/>';
        const mid = '<x:cfvo type="percentile"><m:f>50</m:f></x:cfvo>';
        const high = '<x:cfvo type="max"/>';
        const color = '<x:color rgb="FF102030"/>';
        const pair = color.repeat(2);
        const triple = color.repeat(3);
        const scale = (body: string) => `<x:colorScale>${body}</x:colorScale>`;
        const scaleRule = (body: string) =>
            `<x:cfRule type="colorScale" priority="4">${scale(body)}</x:cfRule>`;

        it('分开保留规则公式和各阈值公式，按位置对应三种颜色', () => {
            const body = `<x:cfRule type="colorScale" priority="4" activePresent="true">
                <m:f>C1&gt;0</m:f>
                <x:colorScale>
                    <x:cfvo type="formula"><m:f>Bounds!$A$1</m:f><x:extLst><ext uri="value"/></x:extLst></x:cfvo>
                    ${mid}${high}
                    <x:color theme="4" tint="-0.25"/><x:color indexed="7"/>${color}
                </x:colorScale><x:extLst/>
            </x:cfRule><m:sqref>C1:C5</m:sqref>`;
            const sheet = parse(body);
            const ext = sheet.extLst[0];
            if (ext?.type !== 'conditionalFormattings') throw new Error('缺少条件格式扩展');
            expect(ext.uri).toBe('{78C0D931-6437-407D-A8EE-F0AAD7539E65}');
            const result = ext.conditionalFormattings[0]?.cfRules[0];
            expect(result).toMatchObject({
                priority: 4,
                activePresent: true,
                f: ['C1>0'],
                colorScale: {
                    cfvos: [
                        {
                            type: 'formula',
                            f: 'Bounds!$A$1',
                            gte: undefined,
                            extLst: [{ type: 'unknown', uri: 'value' }],
                        },
                        { type: 'percentile', f: '50' },
                        { type: 'max', f: undefined },
                    ],
                    colors: [
                        { theme: 4, tint: -0.25 },
                        { indexed: 7, tint: undefined },
                        { rgb: 'FF102030' },
                    ],
                },
            });
            expect(sheet.xmlDocument().root.rawStr()).toContain('Bounds!$A$1');
        });

        it('保留两端的显式数字和百分比，允许省略 xm:f', () => {
            const ext = parse(
                scaleRule(
                    `<x:cfvo type="num"><m:f>0</m:f></x:cfvo><x:cfvo type="percent"/><x:color auto="0"/>${color}`,
                ),
            ).extLst[0];
            if (ext?.type !== 'conditionalFormattings') throw new Error('缺少条件格式扩展');
            expect(ext.conditionalFormattings[0]?.cfRules[0]?.colorScale).toMatchObject({
                cfvos: [
                    { type: 'num', f: '0' },
                    { type: 'percent', f: undefined },
                ],
                colors: [{ auto: false }, { rgb: 'FF102030' }],
            });
        });

        it('标准色阶的 formula 在 colorScale 之后会使工作表读取失败', () => {
            const malformed = `<conditionalFormatting sqref="C1:C5"><cfRule type="colorScale" priority="1">
                <colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF7128"/><color rgb="FFFFEF9C"/></colorScale>
                <formula>C1&gt;0</formula></cfRule></conditionalFormatting>`;
            expect(() => parse(scaleRule(`${low}${high}${pair}`), malformed)).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_WORKSHEET',
                    path: '/xl/worksheets/sheet1.xml',
                }),
            );
        });

        it.each([
            '',
            `${low}${pair}`,
            `${low}${high}${color}`,
            `${low}${high}${triple}`,
            `${low}${mid}${high}${pair}`,
            `${low}${mid}${mid}${high}${color.repeat(4)}`,
            `${low}${color}${high}${color}`,
            `${high}${high}${pair}`,
            `${low}${low}${pair}`,
            `${low}${low}${high}${triple}`,
            `${low}${high}${high}${triple}`,
            `${min}${high}${pair}`,
            `${low}${max}${pair}`,
            `<x:cfvo type="num" gte="1"/>${high}${pair}`,
            `${low}<x:cfvo type="max"><m:f>5</m:f></x:cfvo>${pair}`,
            `${low}<x:cfvo type="num"><x:f>2</x:f></x:cfvo>${pair}`,
            `${low}${high}${color}<color/>`,
            `${low}${high}${color}<x:color tint="1.1"/>`,
            `${low}${high}${color}<x:color rgb="FFFF"/>`,
            `${low}${high}${color}<x:color><x:color/></x:color>`,
            `${low}${high}${pair}<x:extLst/>`,
        ])('拒绝非法数量、顺序、阈值与颜色 %s', (body) => {
            expect(() => parse(scaleRule(body))).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_WORKSHEET',
                    path: '/xl/worksheets/sheet1.xml',
                }),
            );
        });

        it.each([
            '<x:cfRule type="colorScale" priority="1"/>',
            `<x:cfRule type="expression" priority="1">${scale(`${low}${high}${pair}`)}</x:cfRule>`,
            `<x:cfRule type="colorScale" priority="1">${scale(`${low}${high}${pair}`)}<x:dataBar>${min}${max}</x:dataBar></x:cfRule>`,
        ])('拒绝与规则类型冲突的色阶 %s', (body) => {
            expect(() => parse(body)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
            );
        });
    });

    describe('x14 图标集', () => {
        const threshold = '<x:cfvo type="percent"><m:f>0</m:f></x:cfvo>';
        const three = threshold.repeat(3);
        const noIcon = '<x:cfIcon iconSet="NoIcons" iconId="0"/>';
        function iconRule(children: string, attrs = '') {
            return `<x:cfRule type="iconSet" priority="1"><x:iconSet ${attrs}>${children}</x:iconSet></x:cfRule>`;
        }
        it('保留省略的类型、忽略的属性和自定义图标声明顺序', () => {
            const body = `${three}${noIcon}<x:cfIcon iconSet="4Rating" iconId="3"/><x:cfIcon iconSet="5Boxes" iconId="4"/>`;
            const ext = parse(iconRule(body, 'custom="1" percent="0" reverse="1"')).extLst[0];
            if (ext?.type !== 'conditionalFormattings') throw new Error('缺少 x14 条件格式');
            const icons = ext.conditionalFormattings[0]?.cfRules[0]?.iconSet;
            expect(icons).toMatchObject({
                iconSet: undefined,
                custom: true,
                percent: false,
                reverse: true,
                showValue: undefined,
                cfIcons: [
                    { iconSet: 'NoIcons', iconId: 0 },
                    { iconSet: '4Rating', iconId: 3 },
                    { iconSet: '5Boxes', iconId: 4 },
                ],
            });
            expect(icons?.cfvos).toHaveLength(3);
        });
        it.each([
            iconRule(threshold.repeat(2)),
            iconRule(three, 'custom="on"'),
            iconRule(
                `${three}${noIcon.repeat(2)}<x:cfIcon iconId="0" iconSet="3Stars"><x:bad/></x:cfIcon>`,
                'custom="1"',
            ),
            iconRule(
                `${three}${noIcon.repeat(2)}<x:cfIcon iconId="0" iconSet="3Stars"/>`,
                'custom="0"',
            ),
            `<x:cfRule type="expression" priority="1"><x:iconSet>${three}</x:iconSet></x:cfRule>`,
            iconRule(threshold.repeat(6)),
            iconRule(three, 'iconSet="3Unknown"'),
            iconRule(three, 'reverse="on"'),
            iconRule(three, 'custom="true"'),
            iconRule(`${three}${noIcon}`),
            iconRule(`${three}${noIcon}${threshold}`, 'custom="true"'),
            iconRule(`${three}${noIcon.repeat(2)}`, 'custom="true"'),
            iconRule(`${three}${noIcon.repeat(4)}`, 'custom="true"'),
            iconRule(
                `${three}${noIcon.repeat(2)}<x:cfIcon iconSet="NoIcons" iconId="1"/>`,
                'custom="true"',
            ),
            iconRule(
                `${three}${noIcon.repeat(2)}<x:cfIcon iconSet="3Triangles" iconId="3"/>`,
                'custom="true"',
            ),
            iconRule(`${three}${noIcon.repeat(2)}<x:cfIcon iconSet="3Stars"/>`, 'custom="true"'),
            iconRule(`${three}${noIcon.repeat(2)}<x:cfIcon iconId="0"/>`, 'custom="true"'),
            iconRule(`${min}${three}`),
            iconRule(`${three}<x:cfvo type="max"/>`),
            '<x:cfRule type="iconSet" priority="1"/>',
        ])('拒绝非法图标或阈值 %s', (body) => {
            expect(() => parse(body)).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_WORKSHEET',
                    path: '/xl/worksheets/sheet1.xml',
                }),
            );
        });
    });

    it('混合规则可同时读取色阶、图标集和 XML Tree 中的源码片段', () => {
        const sheet = parse(
            `<x:cfRule type="colorScale" priority="1"><x:colorScale><x:cfvo type="min"/><x:cfvo type="max"/><x:color rgb="FFFF0000"/><x:color rgb="FF00FF00"/></x:colorScale></x:cfRule>
            <x:cfRule type="iconSet" priority="2"><x:iconSet iconSet="3Triangles"><x:cfvo type="percent"><m:f>0</m:f></x:cfvo><x:cfvo type="percent"><m:f>33</m:f></x:cfvo><x:cfvo type="percent"><m:f>67</m:f></x:cfvo></x:iconSet></x:cfRule>
            <x:cfRule type="expression" priority="3"><m:f>A1&gt;0</m:f><x:dxf><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill></x:dxf></x:cfRule>
            <m:sqref>A1:A5</m:sqref>`,
        );
        const ext = sheet.extLst[0];
        if (ext?.type !== 'conditionalFormattings')
            throw new Error('missing conditionalFormattings');
        expect(ext.conditionalFormattings[0]?.cfRules).toMatchObject([
            {
                type: 'colorScale',
                priority: 1,
                dataBar: undefined,
                colorScale: { colors: [{ rgb: 'FFFF0000' }, { rgb: 'FF00FF00' }] },
            },
            {
                type: 'iconSet',
                priority: 2,
                dataBar: undefined,
                iconSet: { iconSet: '3Triangles' },
            },
            {
                type: 'expression',
                priority: 3,
                f: ['A1>0'],
                dataBar: undefined,
                dxf: { fill: { patternFill: { bgColor: { rgb: 'FFFFFF00' } } } },
            },
        ]);
        const raw = sheet.xmlDocument().root.rawStr();
        expect(raw).toContain('3Triangles');
        expect(raw).toContain('FFFFFF00');
    });

    it('区域、规则和阈值分别保留其扩展', () => {
        const ext = '<x:extLst><ext uri="extra"><x:payload/></ext></x:extLst>';
        const part =
            parse(`<x:cfRule type="dataBar" id="${id}"><x:dataBar><x:cfvo type="min">${ext}</x:cfvo>${max}
            <x:negativeFillColor theme="3"/><x:axisColor rgb="FF000000"/></x:dataBar>${ext}</x:cfRule>${ext}`);
        const extLst = [{ type: 'unknown', uri: 'extra' }];
        expect(part.extLst[0]).toMatchObject({
            conditionalFormattings: [
                { extLst, cfRules: [{ extLst, dataBar: { cfvos: [{ extLst }, { extLst: [] }] } }] },
            ],
        });
    });

    it.each([
        standard.replace(id, 'bad'),
        standard.replace('</extLst>', `<ext uri="${idUri}"><x:id>${id}</x:id></ext></extLst>`),
        standard.replace('</extLst>', '</extLst><extLst/>'),
        standard.replace(`<x:id>${id}</x:id>`, '<id/>'),
    ])('拒绝非法的标准规则扩展 %s', (base) => {
        expect(() => parse('', base)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });

    const bar = `<x:dataBar negativeBarColorSameAsPositive="1" axisPosition="none">${min}${max}</x:dataBar>`;
    it.each([
        `<x:cfRule type="expression" priority="1">${bar.replace('</x:dataBar>', '<x:fillColor theme="2"/></x:dataBar>')}</x:cfRule>`,
        `<x:cfRule type="dataBar" priority="1">${bar}</x:cfRule>`,
        rule(bar.replace('</x:dataBar>', '<x:fillColor theme="2"/></x:dataBar>')),
        rule(bar.replace('axisPosition="none"', 'axisPosition="middle"')),
        rule(bar.replace('axisPosition="none"', 'axisPosition="none" border="1"')),
        rule(
            bar.replace('negativeBarColorSameAsPositive="1"', 'negativeBarColorSameAsPositive="0"'),
        ),
        rule(
            bar
                .replace(
                    'axisPosition="none"',
                    'axisPosition="none" border="1" negativeBarBorderColorSameAsPositive="0"',
                )
                .replace('</x:dataBar>', '<x:borderColor theme="3"/></x:dataBar>'),
        ),
        '<x:cfRule type="dataBar"/>',
        '<x:cfRule priority="0"/>',
        '<x:cfRule priority="1" id="bad"/>',
        '<x:cfRule priority="1"><m:f/><m:f/><m:f/><m:f/></x:cfRule>',
        '<m:sqref>A1</m:sqref><x:cfRule priority="1"/>',
        '<sqref>A1</sqref>',
        rule('<x:dataBar/>'),
        rule(`<x:dataBar>${max}${min}</x:dataBar>`),
        rule(`<x:dataBar>${min}${max}${max}</x:dataBar>`),
        rule(`<x:dataBar><x:cfvo type="min"><m:f>2</m:f></x:cfvo>${max}</x:dataBar>`),
        rule(`<x:dataBar><x:cfvo type="num" gte="0"/>${max}</x:dataBar>`),
        rule(`<x:dataBar gradient="bad">${min}${max}</x:dataBar>`),
        rule(`<x:dataBar direction="left">${min}${max}</x:dataBar>`),
        rule(`<x:dataBar axisPosition="midpoint">${min}${max}</x:dataBar>`),
        rule(`<x:dataBar maxLength="101">${min}${max}</x:dataBar>`),
        rule(`<x:dataBar minLength="95">${min}${max}</x:dataBar>`),
        rule(`<x:dataBar minLength="40" maxLength="20">${min}${max}</x:dataBar>`),
        rule(`<x:dataBar>${min}${max}<x:axisColor/><x:axisColor/></x:dataBar>`),
        rule(`<x:dataBar>${min}${max}<x:axisColor/><x:fillColor/></x:dataBar>`),
        rule(`<x:dataBar>${min}${max}<x:fillColor rgb="red"/></x:dataBar>`),
        rule(`<x:dataBar>${min}${max}<axisColor/></x:dataBar>`),
    ])('拒绝非法结构 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
    it('拒绝非法区域引用', () => {
        expect(() => parse('<m:sqref>B0</m:sqref>')).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', cellRef: 'B0' }),
        );
    });
});
