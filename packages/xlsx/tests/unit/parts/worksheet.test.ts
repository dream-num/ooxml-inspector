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

    it('跳过未建模的 x14 colorScale、iconSet 与 dxf 子树，并可通过 xmlDocument 查看', () => {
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
            { type: 'colorScale', priority: 1, dataBar: undefined },
            { type: 'iconSet', priority: 2, dataBar: undefined },
            { type: 'expression', priority: 3, f: ['A1>0'], dataBar: undefined },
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

describe('工作表控件声明', () => {
    const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    function read(body: string, strict = false) {
        const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const dr = strict ? 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing' : xdr;
        const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${ns}" xmlns:d="${dr}" xmlns:m="${mc}" xmlns:r="${rel}" xmlns:v="urn:v"><sheetData/>${body}</worksheet>`,
            ),
        ).controls;
    }
    const list = (body: string) => `<controls>${body}</controls>`;
    const control = (body = '', attrs = 'shapeId="1" r:id="id"') =>
        `<control ${attrs}>${body}</control>`;
    const alt = (a: string, b = '') =>
        `<m:AlternateContent><m:Choice Requires="v">${a}</m:Choice>${b}</m:AlternateContent>`;
    const marker =
        '<d:col>1</d:col><d:colOff>-2pt</d:colOff><d:row>0</d:row><d:rowOff>-10</d:rowOff>';
    const pair = `<d:from>${marker}</d:from><d:to>${marker}</d:to>`;
    const props = (body: string) => `<controlPr>${body}</controlPr>`;
    const anchor = (body: string) => `<anchor>${body}</anchor>`;

    it('跳过无关兼容性分支与非主命名空间的同名元素', () => {
        expect(read('')).toEqual([]);
        expect(read(`<v:controls/>${alt('<drawing/><v:controls/>')}`)).toEqual([]);
        expect(read(alt('<drawing/>').replace('Requires="v"', 'Requires="other"'))).toEqual([]);
        expect(
            read('<m:AlternateContent><m:Choice><other/></m:Choice></m:AlternateContent>'),
        ).toEqual([]);
    });
    it('直接声明保留名称原文、大小写和顺序，不检查关系目标', () => {
        const named = (name: string) => control('', `shapeId="67098623" name="${name}" r:id="id"`);
        const entries = read(
            list(
                control() +
                    named('Flag') +
                    named('flag') +
                    named('Check_x0041_') +
                    named('A'.repeat(32)),
            ),
        );
        expect(entries[0]).toEqual({
            type: 'control',
            shapeId: 1,
            rId: 'id',
            name: undefined,
            controlPr: undefined,
        });
        expect(entries.map((x) => x.type === 'control' && x.name)).toEqual([
            undefined,
            'Flag',
            'flag',
            'Check_x0041_',
            'A'.repeat(32),
        ]);
    });
    it.each([false, true])(
        '按 Schema 接收绘图命名空间的端点，保留偏移单位、显式属性及图片关系，Strict=%s',
        (strict) => {
            const body = `<controlPr locked="1" defaultSize="false" print="1" disabled="true" recalcAlways="0" uiObject="0" autoFill="1" autoLine="0" autoPict="0" macro="A_x0020_B" altText="a_x000D_b" linkedCell="$C$1" listFillRange="List" cf="pict" r:id="image"><anchor sizeWithCells="1" moveWithCells="0" z-order="2">${pair}</anchor></controlPr>`;
            const p = {
                namespace: strict ? 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing' : xdr,
                col: 1,
                colOff: '-2pt',
                row: 0,
                rowOff: -10,
            };
            expect(read(list(control(body)), strict)).toMatchObject([
                {
                    rId: 'id',
                    controlPr: {
                        locked: true,
                        defaultSize: false,
                        print: true,
                        disabled: true,
                        recalcAlways: false,
                        uiObject: false,
                        autoFill: true,
                        autoLine: false,
                        autoPict: false,
                        macro: 'A B',
                        altText: 'a\rb',
                        linkedCell: '$C$1',
                        listFillRange: 'List',
                        cf: 'pict',
                        rId: 'image',
                        anchor: {
                            sizeWithCells: true,
                            moveWithCells: false,
                            zOrder: 2,
                            from: p,
                            to: p,
                        },
                    },
                },
            ]);
        },
    );
    it('控件列表与内层条目分别按 Choice 的作用域解析同名前缀', () => {
        const inner = alt(control()).replace('Requires="v"', 'xmlns:v="urn:inner" Requires="v v"');
        expect(read(alt(list(inner)))).toMatchObject([
            {
                choices: [
                    {
                        requiresNamespaces: ['urn:v'],
                        controls: [
                            {
                                choices: [
                                    {
                                        requires: 'v v',
                                        requiresNamespaces: ['urn:inner', 'urn:inner'],
                                    },
                                ],
                            },
                        ],
                    },
                ],
            },
        ]);
    });
    it('分别保留列表和条目的兼容性分支，同一名称可在互斥分支重复', () => {
        const entry = control('', 'shapeId="7" r:id="id" name="n"');
        const items = alt(
            entry,
            `<m:Choice Requires="v  d"><v:control/></m:Choice><m:Fallback>${entry}</m:Fallback>`,
        );
        const expected = { type: 'control', name: 'n' };
        expect(read(alt(list(items), '<m:Fallback/>'))).toMatchObject([
            {
                type: 'alternateContent',
                scope: 'controls',
                choices: [
                    {
                        requires: 'v',
                        controls: [
                            {
                                type: 'alternateContent',
                                scope: 'control',
                                choices: [
                                    { requires: 'v', controls: [expected] },
                                    {
                                        requires: 'v  d',
                                        requiresNamespaces: ['urn:v', xdr],
                                        controls: [],
                                    },
                                ],
                                fallback: { controls: [expected] },
                            },
                        ],
                    },
                ],
                fallback: { controls: [] },
            },
        ]);
    });
    it('直接声明按 65535 计数，避免用兼容性分支数代替条目数', () => {
        const limit = control().repeat(65535);
        expect(read(list(limit))).toHaveLength(65535);
        expect(() => read(list(limit + control()))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
    it('限制兼容性分支嵌套深度', () => {
        let body = control();
        for (let i = 0; i < 32; i++) body = alt(body);
        expect(read(list(body))).toHaveLength(1);
        expect(() => read(list(alt(body)))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
    it('偏移错误在工作表层保留下层异常', () => {
        expect(() =>
            read(list(control(props(anchor(pair.replace('-2pt', 'invalid')))))),
        ).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                cause: expect.objectContaining({ code: 'INVALID_DRAWING' }),
            }),
        );
    });
    const single = list(control());
    it.each([
        list(''),
        list('<v:control/>'),
        list('<other/>'),
        single + single,
        alt(single + single),
        ...[
            'shapeId="2"',
            'shapeId="1" r:id=" "',
            'r:id="r"',
            'shapeId="0" r:id="r"',
            'shapeId="67098624" r:id="r"',
            'shapeId="&#160;1" r:id="r"',
            `shapeId="1" r:id="r" name="${'x'.repeat(33)}"`,
        ].map((a) => list(control('', a))),
        list(control('', 'shapeId="1" r:id="r" name="A"').repeat(2)),
        ...[
            '<bad/>',
            '<controlPr/>',
            props('<bad/>'),
            props(anchor(pair)).repeat(2),
            props(anchor(pair).repeat(2)),
            props(anchor(pair)).replace('<controlPr>', '<controlPr print="2">'),
            props(anchor(pair)).replace('<controlPr>', '<controlPr r:id=""/>'),
            ...[
                '',
                pair + pair,
                pair.replaceAll('from', 'to'),
                pair.replace('<d:col>1', '<d:col>-1'),
                pair.replace('0</d:row>', '2147483648</d:row>'),
                pair.replace('-2pt', 'nan'),
                pair.replace('<d:row>0</d:row>', ''),
                pair.replaceAll('d:row', 'v:row'),
            ].map((v) => props(anchor(v))),
            props(anchor(pair)).replace('<anchor>', '<anchor moveWithCells="2">'),
            props(anchor(pair)).replace('<anchor>', '<anchor z-order="-1">'),
        ].map((b) => list(control(b))),
        ...['missing', 'v missing', '123', 'v:x', 'xmlns'].map((p) =>
            alt(single).replace('Requires="v"', `Requires="${p}"`),
        ),
        alt(list(alt(control()).replace('Requires="v"', 'Requires="missing"'))),
        alt('<v:other/>', `<m:Fallback>${single}</m:Fallback>`).replace(
            'Requires="v"',
            'Requires="missing"',
        ),
        alt(single, control()),
        alt(single, single),
        list(alt(control(), control())),
        `<m:AlternateContent>${single}</m:AlternateContent>`,
        alt(single).replace('Requires="v"', ''),
        alt(single).replace('Requires="v"', 'Requires=" "'),
        alt(single, '<m:Fallback/><m:Fallback/>'),
        alt(single, '<m:Fallback/><m:Choice Requires="v"/>'),
        alt(single).replace('Requires="v"', 'm:Requires="v"'),
        alt(single).replace('Requires="v"', 'Requires="v" xml:lang="en"'),
        list(alt(control()).replace('Requires="v"', '')),
        list('<m:AlternateContent/>'),
    ])('结构和词法错误定位到工作表 %#', (body) => {
        expect(() => read(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
});
