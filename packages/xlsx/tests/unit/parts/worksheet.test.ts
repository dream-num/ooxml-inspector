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

it('工作表未知扩展的子元素保留文本和属性值开头的 U+FEFF', () => {
    const sheet = parseWorksheetPart(
        makeWorksheetPart(`<worksheet xmlns="${SPREADSHEET_NS}" xmlns:x="urn:example">
            <sheetData/><extLst><ext uri="other"><x:v name="&#xFEFF;West">\uFEFF</x:v></ext></extLst>
        </worksheet>`),
    );
    const ext = sheet.extLst[0];
    if (ext?.type !== 'unknown') throw new Error('预期为未知扩展');
    const child = ext.node.child('v', 'urn:example');
    expect(child?.text()).toBe('\uFEFF');
    expect(child?.attr('name')).toBe('\uFEFFWest');
});

describe('标准数据验证的子元素顺序与兼容性分支', () => {
    const choice = '<mc:Choice Requires="x12ac"/>';
    const alt = `<mc:AlternateContent>${choice}</mc:AlternateContent>`;
    const list = '<x12ac:list/>';
    const first = '<formula1/>';
    const second = '<formula2/>';
    it.each([
        first + list,
        second + list,
        list + list,
        first + first,
        second + second,
        alt + alt,
        second + alt,
        '<mc:AlternateContent/>',
        '<mc:AlternateContent><mc:Choice Requires="unbound"/></mc:AlternateContent>',
        '<mc:AlternateContent><mc:Choice Requires=" "/></mc:AlternateContent>',
        `<mc:AlternateContent><mc:Fallback/>${choice}</mc:AlternateContent>`,
        `<mc:AlternateContent><mc:Choice Requires="alt">${first}${list}</mc:Choice></mc:AlternateContent>`,
        `<mc:AlternateContent>${choice}<mc:Fallback>${second}${first}</mc:Fallback></mc:AlternateContent>`,
        `<mc:AlternateContent>${choice}<mc:Fallback>${list}${list}</mc:Fallback></mc:AlternateContent>`,
        `<mc:AlternateContent>${choice}<mc:Fallback>${alt}</mc:Fallback></mc:AlternateContent>`,
        `<mc:AlternateContent>${choice}<mc:Fallback><formula1 xmlns="${SPREADSHEET_STRICT_NS}"/></mc:Fallback></mc:AlternateContent>`,
        `<mc:AlternateContent>${choice}<mc:Fallback><x12ac:other/></mc:Fallback></mc:AlternateContent>`,
        `<mc:AlternateContent>${choice}<mc:Fallback><formula3/></mc:Fallback></mc:AlternateContent>`,
        `<mc:AlternateContent>${choice}<mc:Fallback><mc:Fallback/></mc:Fallback></mc:AlternateContent>`,
        `<mc:AlternateContent>${first}${choice}</mc:AlternateContent>`,
        `<mc:AlternateContent>${list}${choice}</mc:AlternateContent>`,
    ])('解析时拒绝非法声明，包括未选中的分支 %s', (content) => {
        const part = makeWorksheetPart(`<worksheet xmlns="${SPREADSHEET_NS}"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" xmlns:alt="urn:unsupported">
            <sheetData/><dataValidations><dataValidation sqref="A2:A4">${content}</dataValidation></dataValidations>
        </worksheet>`);
        expect(() => parseWorksheetPart(part)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET', path: part.path }),
        );
    });

    it('分支内未知命名空间子元素会被静默跳过', () => {
        const part = makeWorksheetPart(`<worksheet xmlns="${SPREADSHEET_NS}"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" xmlns:alt="urn:unsupported">
            <sheetData/><dataValidations><dataValidation sqref="A2:A4">
                <mc:AlternateContent>
                    <mc:Choice Requires="alt"><alt:custom/><x12ac:list>"A"</x12ac:list></mc:Choice>
                    <mc:Fallback><alt:custom/><formula1>"B"</formula1></mc:Fallback>
                </mc:AlternateContent>
            </dataValidation></dataValidations>
        </worksheet>`);
        const dv = parseWorksheetPart(part).dataValidations?.dataValidations[0];
        expect(dv?.alternateContent).toEqual({
            choices: [
                {
                    requires: 'alt',
                    requiresNamespaces: ['urn:unsupported'],
                    list: '"A"',
                    formula1: undefined,
                    formula2: undefined,
                },
            ],
            fallback: { list: undefined, formula1: '"B"', formula2: undefined },
        });
    });
});

describe('工作表和自动筛选的标识', () => {
    const xr = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
    const uid = '{ABCDEF01-2345-6789-ABCD-0123456789AB}';

    it('按命名空间读取，分别保留工作表和筛选的省略', () => {
        const sheet = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${xr}" r:uid="&#x9;${uid} ">
                <autoFilter uid="ignored"/>
            </worksheet>`,
            ),
        );
        expect(sheet.uid).toBe(uid);
        expect(sheet.autoFilter).toHaveProperty('uid', undefined);

        const filtered = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:xr="urn:other" xr:uid="other">
                <autoFilter xmlns:x="${xr}" x:uid="${uid}"/>
            </worksheet>`,
            ),
        );
        expect(filtered.uid).toBeUndefined();
        expect(filtered.autoFilter?.uid).toBe(uid);
    });

    it.each([
        ['worksheet', ''],
        ['worksheet', uid.toLowerCase()],
        ['autoFilter', uid.slice(1, -1)],
        ['autoFilter', `&#xA0;${uid}`],
    ])('拒绝 %s 上不符合 ST_Guid 的 xr:uid %s', (element, value) => {
        const attr = `xr:uid="${value}"`;
        expectError(
            `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:xr="${xr}" ${element === 'worksheet' ? attr : ''}>
                <autoFilter ${element === 'autoFilter' ? attr : ''}/>
            </worksheet>`,
            'INVALID_WORKSHEET',
        );
    });
});

describe('工作表和行的 x14ac:dyDescent', () => {
    const ac = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';

    function parse(sheetAttrs: string, rowAttrs: string) {
        return parseWorksheetPart(
            makeWorksheetPart(`<worksheet xmlns="${SPREADSHEET_NS}" xmlns:ac="${ac}" xmlns:x14ac="urn:other">
                <sheetFormatPr defaultRowHeight="16" ${sheetAttrs}/>
                <sheetData><row r="1" ${rowAttrs}/></sheetData>
            </worksheet>`),
        );
    }

    it.each([
        ['', '', undefined, undefined],
        ['ac:dyDescent="0.25"', '', 0.25, undefined],
        ['ac:dyDescent="0.25"', 'ac:dyDescent="0.3"', 0.25, 0.3],
        ['', 'ac:dyDescent="-5e-1"', undefined, -0.5],
        ['ac:dyDescent="0"', 'ac:dyDescent="-0.5"', 0, -0.5],
    ] as const)('独立保留工作表和行的声明（%s，%s）', (sheetAttrs, rowAttrs, sheet, row) => {
        const ws = parse(sheetAttrs, rowAttrs);
        expect(ws.sheetFormatPr).toMatchObject({
            defaultRowHeight: 16,
            customHeight: undefined,
            dyDescent: sheet,
        });
        expect(ws.rows.get(1)).toMatchObject({
            ht: undefined,
            customHeight: undefined,
            dyDescent: row,
        });
        expect(ws.diagnostics).toEqual([]);
    });

    it('保留负数和零，不改写显式行高和 customHeight', () => {
        const ws = parse(
            'ac:dyDescent="-0.5" customHeight="0"',
            'ac:dyDescent="0" ht="24" customHeight="0"',
        );
        expect(ws.sheetFormatPr).toMatchObject({ dyDescent: -0.5, customHeight: false });
        expect(ws.rows.get(1)).toMatchObject({ dyDescent: 0, ht: 24, customHeight: false });
    });

    it('忽略无前缀及命名空间错误的同名属性', () => {
        const attrs = 'dyDescent="1" x14ac:dyDescent="2"';
        const ws = parse(attrs, attrs);
        expect(ws.sheetFormatPr).toHaveProperty('dyDescent', undefined);
        expect(ws.rows.get(1)).toHaveProperty('dyDescent', undefined);
    });

    it.each(['', 'bad', 'INF', '-INF', 'NaN', '1e999'])(
        '两处均拒绝非法或非有限值 "%s"',
        (value) => {
            const attr = `ac:dyDescent="${value}"`;
            for (const read of [() => parse(attr, ''), () => parse('', attr)]) {
                expect(read).toThrowError(
                    expect.objectContaining({
                        name: 'XlsxError',
                        code: 'INVALID_WORKSHEET',
                        path: '/xl/worksheets/sheet1.xml',
                    }),
                );
            }
        },
    );
});

describe('工作表超链接的修订标识', () => {
    const xr = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
    const uid = '{ABCDEF01-2345-6789-ABCD-0123456789AB}';

    it('区分标识、关系和工作表，按命名空间读取并保留多格引用', () => {
        const sheet = parseWorksheetPart(
            makeWorksheetPart(`<worksheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"
                xmlns:rev="${xr}" xmlns:xr="urn:other" rev:uid="${uid}">
                <sheetData/><hyperlinks>
                    <hyperlink ref="a1:b1" r:id="rId1" rev:uid="&#x9;${uid}&#xD;"/>
                    <hyperlink ref="C1" r:id="rId1" uid="ignored" xr:uid="ignored"/>
                    <hyperlink ref="D1" location="Main!E1" rev:uid="${uid}"/>
                </hyperlinks>
            </worksheet>`),
        );
        expect(sheet.hyperlinks).toMatchObject([
            { ref: 'a1:b1', rId: 'rId1', uid },
            { ref: 'C1', rId: 'rId1', uid: undefined },
            { ref: 'D1', rId: undefined, uid },
        ]);
    });

    it.each(['', uid.toLowerCase(), uid.slice(1, -1), `&#xA0;${uid}`])(
        '拒绝不符合 ST_Guid 的标识 %s',
        (value) => {
            expectError(
                `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:xr="${xr}"><sheetData/>
                    <hyperlinks><hyperlink ref="A1" location="Main!B1" xr:uid="${value}"/></hyperlinks>
                </worksheet>`,
                'INVALID_WORKSHEET',
            );
        },
    );
});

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
                    <mergeCell ref="a1:B1"/>
                    <mergeCell ref="C3:D4"/>
                </mergeCells>
                <extLst><ext uri="{ignored}"><unknown/></ext></extLst>
            </worksheet>`,
        );

        const ws = parseWorksheetPart(part);
        expect(ws.path).toBe('/xl/worksheets/sheet1.xml');
        expect(ws.rawPart).toBe(part);

        expect(ws.dimension).toEqual({ ref: 'a1:d5' });

        // 省略的可选属性忠实保留 undefined
        expect(ws.sheetFormatPr).toEqual({
            baseColWidth: 10,
            defaultColWidth: undefined,
            defaultRowHeight: 15,
            dyDescent: undefined,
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
            dyDescent: undefined,
            customHeight: true,
            hidden: undefined,
            outlineLevel: undefined,
            collapsed: undefined,
            thickTop: undefined,
            thickBot: undefined,
            ph: true,
        });

        expect(r1?.cells.get(1)).toEqual({
            extLst: [],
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
            extLst: [],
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
                bx: undefined,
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

        expect(ws.mergeCells).toEqual([{ ref: 'a1:B1' }, { ref: 'C3:D4' }]);

        const raw = ws.xmlDocument();
        expect(raw.root.name).toBe('worksheet');
        expect(ws.xmlDocument()).toBe(raw);
    });

    it('工作表首页码 -1 记诊断，保留打印开关，其他负数仍拒绝', () => {
        const xml = `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/><pageSetup firstPageNumber="-1" useFirstPageNumber="1"/></worksheet>`;
        const parse = (raw: string) => parseWorksheetPart(makeWorksheetPart(raw));
        const part = parse(xml);
        expect(part.pageSetup).toMatchObject({
            firstPageNumber: undefined,
            useFirstPageNumber: true,
        });
        expect(part.diagnostics).toMatchObject([
            {
                code: 'INVALID_VALUE',
                element: 'pageSetup',
                attribute: 'firstPageNumber',
                rawValue: '-1',
            },
        ]);
        expect(() => parse(xml.replace('-1', '-2'))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
        expect(parse(xml.replace('-1', '4294967295')).pageSetup?.firstPageNumber).toBe(4294967295);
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
                extLst: [],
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
                pivotSelections: [],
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

    it('标准数据验证保留超过 x14 标题上限的文本', () => {
        const title = 'A'.repeat(256);
        const ws = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_STRICT_NS}"><sheetData/>
                    <dataValidations><dataValidation sqref="A1" promptTitle="${title}"/></dataValidations>
                </worksheet>`,
            ),
        );
        expect(ws.dataValidations?.dataValidations[0]?.promptTitle).toBe(title);
        expect(ws.diagnostics).toEqual([]);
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
            count: 2,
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
                ref: 'd1',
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
                        <sortState ref="a2:F10" caseSensitive="1" sortMethod="pinYin">
                            <sortCondition ref="b2:b10" descending="1" sortBy="value"/>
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

        expect(ws.autoFilter?.ref).toBe('a1:f10');
        expect(ws.autoFilter?.filterColumns).toHaveLength(6);
        expect(ws.autoFilter?.filterColumns[0]).toMatchObject({
            colId: 0,
            showButton: true,
            filters: {
                blank: true,
                calendarType: 'gregorian',
                filters: [{ type: 'filter', val: 'Alpha 1' }],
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
            ref: 'a2:F10',
            caseSensitive: true,
            sortMethod: 'pinYin',
            sortConditions: [{ ref: 'b2:b10', descending: true, sortBy: 'value' }],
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
            extLst: [],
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
    it('重复 uid 不合并迷你图组', () => {
        const sheet = parse(group(uid) + group(uid, list('<m:sqref>E2</m:sqref>')));
        const id = '{A1111111-2222-3333-4444-555555555555}';
        expect(sheet.extLst[0]).toMatchObject({
            sparklineGroups: [
                { uid: id, sparklines: [{ sqref: { text: 'D1' } }] },
                { uid: id, sparklines: [{ sqref: { text: 'E2' } }] },
            ],
        });
        expect(sheet.diagnostics).toEqual([]);
    });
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
    it.each([
        ['adjusted="1"', undefined],
        ['adjusted="true" adjust="0"', false],
    ] as const)('保留独立声明的目标属性 %s', (attrs, adjust) => {
        const sheet = parse(group('', list(`<m:sqref ${attrs}>E1</m:sqref>`)));
        expect(sheet.extLst[0]).toMatchObject({
            sparklineGroups: [{ sparklines: [{ sqref: { text: 'E1', adjusted: true, adjust } }] }],
        });
        expect(sheet.diagnostics).toEqual([]);
    });
    it.each([
        ['', undefined],
        ['maxAxisType="individual"', 'individual'],
    ] as const)('保留非自定义轴的手动界限 %s', (attrs, maxAxisType) => {
        const sheet = parse(group(`manualMin="0" minAxisType="group" manualMax="1" ${attrs}`));
        expect(sheet.extLst[0]).toMatchObject({
            sparklineGroups: [{ manualMin: 0, minAxisType: 'group', manualMax: 1, maxAxisType }],
        });
        expect(sheet.diagnostics).toEqual([]);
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
    it.each(['edited="yes"', 'split="2"', 'adjusted="x"', 'adjust="no"'])(
        '拒绝非法目标属性 %s',
        (attrs) => {
            expect(() => parse(group('', list(`<m:sqref ${attrs}>E1</m:sqref>`)))).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_WORKSHEET',
                    path: '/xl/worksheets/sheet1.xml',
                }),
            );
        },
    );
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
        group('manualMax="bad"'),
        group('manualMin="NaN" minAxisType="group"'),
        group('r:uid="bad"'),
        group(uid.toLowerCase()),
        group(uid) + group(),
        group() + group(uid),
        group(uid) + group(uid) + group(),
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

describe('标准数据验证的计数与标识', () => {
    const uid = '{ABCDEF01-2345-6789-ABCD-0123456789AB}';
    function xml(count: string, id: string) {
        return `<worksheet xmlns="${SPREADSHEET_STRICT_NS}"
            xmlns:rev="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
            xmlns:xr="urn:other" rev:uid="${uid}">
            <sheetData/>
            <dataValidations ${count}>
                <dataValidation sqref="A1 A3" rev:uid="${id}"/>
                <dataValidation sqref="B1" uid="ignored" xr:uid="ignored"/>
            </dataValidations>
        </worksheet>`;
    }

    it.each([undefined, 0, 3, 4294967295])('独立保留 count=%s 和每条规则的标识', (count) => {
        const attr = count === undefined ? '' : `count="${count}"`;
        const sheet = parseWorksheetPart(makeWorksheetPart(xml(attr, `&#x9;${uid}&#xD;`)));
        expect(sheet.dataValidations).toHaveProperty('count', count);
        expect(sheet.dataValidations?.dataValidations).toMatchObject([
            { sqref: 'A1 A3', uid },
            { sqref: 'B1', uid: undefined },
        ]);
    });

    it.each(['', uid.toLowerCase(), uid.slice(1, -1), `&#xA0;${uid}`])(
        '拒绝不符合 ST_Guid 的标识 %s',
        (id) => expectError(xml('', id), 'INVALID_WORKSHEET'),
    );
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

    it('按实际条数限制扩展验证，保留容器的 count 声明', () => {
        const rule = '<v:dataValidation><m:sqref>B2</m:sqref></v:dataValidation>';
        const rules = rule.repeat(65_534);
        const ext = parse(`<v:dataValidations count="65535">${rules}</v:dataValidations>`)
            .extLst[1];
        if (ext?.type !== 'dataValidations') throw new Error('缺少数据验证扩展');
        expect(ext.count).toBe(65_535);
        expect(ext.dataValidations).toHaveLength(65_534);
        expect(() => parse(`<v:dataValidations>${rules}${rule}</v:dataValidations>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    }, 15_000);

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

    it('目标声明 adjusted 时不补写 adjust', () => {
        const sheet = parse(extension('<m:sqref adjusted="1">B2</m:sqref>'));
        expect(sheet.extLst[1]).toMatchObject({
            dataValidations: [{ sqref: { text: 'B2', adjusted: true, adjust: undefined } }],
        });
        expect(sheet.diagnostics).toEqual([]);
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
        expect(parse(extension(list + refs, 'type="custom"')).extLst[1]).toMatchObject({
            dataValidations: [{ type: 'custom', list: '"Red,Blue","Gold"' }],
        });
        for (const attrs of ['', 'type="whole"']) {
            expect(() => parse(extension(list + refs, attrs))).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
            );
        }
        expect(() => parse(extension(list + formula + refs, 'type="list"'))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
    const second = '<v:formula2><m:f>Sheet2!A4</m:f></v:formula2>';
    const firstText = 'Sheet2!$A$1:$A$3';
    it.each([
        ['type="whole"', second, undefined, 'Sheet2!A4'],
        ['type="whole"', formula, firstText, undefined],
        ['type="whole" operator="equal"', formula + second, firstText, 'Sheet2!A4'],
        ['type="list"', '', undefined, undefined],
        ['type="list"', formula + second, firstText, 'Sheet2!A4'],
        ['type="none"', formula, firstText, undefined],
    ] as const)('按元素名保留公式声明 %s %s', (attrs, body, first, last) => {
        const part = parse(extension(body + refs, attrs));
        expect(part.extLst[1]).toMatchObject({
            dataValidations: [
                {
                    formula1: first === undefined ? undefined : { f: first },
                    formula2: last === undefined ? undefined : { f: last },
                },
            ],
        });
        expect(part.diagnostics).toEqual([]);
    });
    it('保留公式与运算符的省略状态', () => {
        expect(parse(extension(formula + second + refs, 'type="decimal"')).extLst[1]).toMatchObject(
            {
                dataValidations: [{ operator: undefined, formula2: { f: 'Sheet2!A4' } }],
            },
        );
        expect(
            parse(extension(formula + refs, 'type="whole" operator="equal"')).extLst[1],
        ).toMatchObject({
            dataValidations: [{ operator: 'equal', formula2: undefined }],
        });
    });
    it.each(['errorTitle', 'promptTitle', 'error', 'prompt'])(
        '按解码后的 UTF-16 代码单元检查 %s，保留 255 个单元且不记诊断',
        (name) => {
            const text = 'A'.repeat(252);
            const value = `${text}_x0042_😀`;
            const part = parse(extension(formula + refs, `type="list" ${name}="${value}"`));
            expect(part.extLst[1]).toMatchObject({
                dataValidations: [{ [name]: `${text}B😀` }],
            });
            expect(part.diagnostics).toEqual([]);
            for (const tooLong of [`${value}C`, 'A'.repeat(256)]) {
                expect(() =>
                    parse(extension(formula + refs, `type="list" ${name}="${tooLong}"`)),
                ).toThrowError(expect.objectContaining({ code: 'INVALID_WORKSHEET' }));
            }
        },
    );
    it.each([
        extension('<m:sqref split="bad">B2</m:sqref>'),
        extension(second + second + refs, 'type="whole"'),
        extension(
            `<a:list xmlns:a="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac">A</a:list>${second}${refs}`,
            'type="list"',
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
        extension(refs, 'r:uid="&#xA0;{ABCDEF01-2345-6789-ABCD-0123456789AB}"'),
        extension(refs, '', 'count="-1"'),
    ])('拒绝非法扩展载荷 %s', (payload) => {
        expect(() => parse(payload)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });

    it('保留单独的 #REF!、首尾 XML 空白和跟踪属性，不记诊断', () => {
        const text = ' \t#REF!\n';
        const part = parse(extension(`<m:sqref edited="1">${text}</m:sqref>`));
        expect(part.extLst[1]).toMatchObject({
            dataValidations: [{ sqref: { text, edited: true } }],
        });
        expect(part.diagnostics).toEqual([]);
    });

    it.each(['B2 A0', 'B2 #REF!', '#REF! B2', '#REF! #REF!', '#N/A', '\u00a0#REF!'])(
        '报告非法区域的原始文本 %s',
        (cellRef) => {
            expect(() => parse(extension(`<m:sqref>${cellRef}</m:sqref>`))).toThrowError(
                expect.objectContaining({ code: 'INVALID_CELL_REF', cellRef }),
            );
        },
    );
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
    function parse(body: string, base = '', ns = SPREADSHEET_STRICT_NS) {
        return parseWorksheetPart(
            makeWorksheetPart(`<worksheet xmlns="${ns}"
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

    const linked = rule(`<x:dataBar>${min}${max}</x:dataBar>`);
    it('两处大写 GUID 均不产生诊断', () => {
        expect(parse(linked, standard).diagnostics).toEqual([]);
    });

    it('保留两处 GUID 的大小写，按文本和属性分别记录原文', () => {
        const lower = id.toLowerCase();
        const mixed = id.replace('D', 'd');
        const sheet = parse(linked.replace(id, mixed), standard.replace(id, ` ${lower} `));
        expect(sheet.conditionalFormattings[0]?.cfRules[0]?.extLst[1]).toMatchObject({
            type: 'cfRuleId',
            id: lower,
        });
        const ext = sheet.extLst[0];
        if (ext?.type !== 'conditionalFormattings') throw new Error('缺少条件格式扩展');
        expect(ext.conditionalFormattings[0]?.cfRules[0]?.id).toBe(mixed);
        const common = { code: 'INVALID_VALUE', path: sheet.path, message: expect.any(String) };
        expect(sheet.diagnostics).toStrictEqual([
            { ...common, element: 'id', rawValue: ` ${lower} ` },
            { ...common, element: 'cfRule', attribute: 'id', rawValue: mixed },
        ]);
        expect(sheet.diagnostics[0]).not.toHaveProperty('attribute');
    });

    it.each([id.slice(1, -1), id.replace('D', 'G'), id.replace('DA', 'a')])(
        '两处均拒绝非法 GUID %s',
        (bad) => {
            const error = expect.objectContaining({ code: 'INVALID_WORKSHEET' });
            expect(() => parse(linked, standard.replace(id, bad))).toThrowError(error);
            expect(() => parse(linked.replace(id, bad), standard)).toThrowError(error);
        },
    );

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
                extLst: [],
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
            expect(rules?.[2]?.dxf?.extLst).toMatchObject([{ type: 'unknown', uri: 'extra' }]);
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
        it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
            '内联差量格式拒绝另一变体的直接子元素 %s',
            (ns) => {
                const other = ns === SPREADSHEET_NS ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
                for (const name of ['notAStyle', 'font', 'extLst']) {
                    const body = expression(`<x:dxf><${name} xmlns="${other}"/></x:dxf>`);
                    expect(() => parse(body, '', ns)).toThrowError(
                        expect.objectContaining({
                            code: 'INVALID_WORKSHEET',
                            path: '/xl/worksheets/sheet1.xml',
                            cause: expect.objectContaining({ code: 'INVALID_STYLES' }),
                        }),
                    );
                }
            },
        );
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
            <x:cfRule type="expression" priority="3"><m:f>A1&gt;0</m:f><x:dxf><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill><extLst><ext uri="inner"><x:extra/></ext></extLst></x:dxf></x:cfRule>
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
                dxf: {
                    fill: { patternFill: { bgColor: { rgb: 'FFFFFF00' } } },
                    extLst: [{ uri: 'inner' }],
                },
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

    const black = { rgb: 'FF000000' };
    const same = 'negativeBarColorSameAsPositive="1"';
    const noAxis = `${same} axisPosition="none"`;
    const middle = `${same} border="1" axisPosition="middle"`;
    const border = '<x:borderColor rgb="FF000000"/>';
    const axis = '<x:axisColor rgb="FF000000"/>';
    it.each([
        [
            'axisPosition="none"',
            '',
            { negativeBarColorSameAsPositive: undefined, negativeFillColor: undefined },
        ],
        [middle, border, { axisPosition: 'middle', borderColor: black, axisColor: undefined }],
        [noAxis, axis, { axisPosition: 'none', axisColor: black }],
        [middle, axis, { border: true, borderColor: undefined, axisColor: black }],
        [noAxis, border, { border: undefined, borderColor: black }],
        [noAxis, '<x:fillColor rgb="FF638EC6"/>', { fillColor: { rgb: 'FF638EC6' } }],
        [
            'negativeBarColorSameAsPositive="0"',
            '',
            { negativeBarColorSameAsPositive: false, negativeFillColor: undefined },
        ],
        [
            'border="1" negativeBarBorderColorSameAsPositive="0"',
            border,
            { negativeBorderColor: undefined },
        ],
        [noAxis, '<x:negativeBorderColor theme="3"/>', { negativeBorderColor: { theme: 3 } }],
    ] as const)('补充数据条按原文保留颜色与省略项 %s %s', (attrs, colors, expected) => {
        const sheet = parse(rule(`<x:dataBar ${attrs}>${min}${max}${colors}</x:dataBar>`));
        expect(sheet.diagnostics).toEqual([]);
        expect(sheet.extLst[0]).toMatchObject({
            conditionalFormattings: [{ cfRules: [{ priority: undefined, dataBar: expected }] }],
        });
    });

    const bar = `<x:dataBar ${noAxis}>${min}${max}</x:dataBar>`;
    it.each([undefined, 0, -1, -2147483648, 2147483647])(
        '数据条区分省略的优先级与显式整数 %s',
        (priority) => {
            const attr = priority === undefined ? '' : ` priority="${priority}"`;
            const sheet = parse(`<x:cfRule type="dataBar"${attr}>${bar}</x:cfRule>`);
            expect(sheet.diagnostics).toEqual([]);
            expect(sheet.extLst[0]).toMatchObject({
                conditionalFormattings: [{ cfRules: [{ priority }] }],
            });
        },
    );

    it('独立数据条允许省略填充色', () => {
        const sheet = parse(`<x:cfRule type="dataBar" priority="1">${bar}</x:cfRule>`);
        expect(sheet.diagnostics).toEqual([]);
        expect(sheet.extLst[0]).toMatchObject({
            conditionalFormattings: [
                { cfRules: [{ priority: 1, dataBar: { fillColor: undefined } }] },
            ],
        });
    });

    it.each([
        `<x:cfRule type="expression" priority="1">${bar}</x:cfRule>`,
        '<x:cfRule type="dataBar"/>',
        '<x:cfRule priority=""/>',
        '<x:cfRule priority="abc"/>',
        '<x:cfRule priority="1.5"/>',
        '<x:cfRule priority="2147483648"/>',
        '<x:cfRule priority="-2147483649"/>',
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

describe('工作表自定义视图', () => {
    const guid = '{12345678-1234-ABCD-ABCD-123456789ABC}';
    function parse(body: string) {
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:x="urn:test"><sheetData/>${body}</worksheet>`,
            ),
        ).customSheetViews;
    }
    const view = (content: string, attrs = '') =>
        `<customSheetView guid="${guid}" ${attrs}>${content}</customSheetView>`;
    const group = (s: string) => `<customSheetViews>${s}</customSheetViews>`;
    it.each([9, 10, 400, 401, 4294967295])('保留工作表缩放声明 %i', (scale) => {
        expect(parse(group(view('', `scale="${scale}"`)))[0]?.scale).toBe(scale);
    });
    it('普通视图和自定义视图分开，允许未解引用的 GUID 与显式零缩放', () => {
        expect(parse('')).toEqual([]);
        const [v] = parse(
            group(
                view(
                    '<pane xSplit="2"/><selection activeCell="B2"/><extLst><ext uri="v"><x:a/></ext></extLst>',
                    'scale="0" view="pageBreakPreview" topLeftCell="b2" colorId="64" state="veryHidden" showRuler="0" showRowCol="0" zeroValues="1" fitToPage="1" showFormulas="true" hiddenColumns="1" filterUnique="1" outlineSymbols="0"',
                ),
            ),
        );
        expect(v).toMatchObject({
            guid,
            scale: 0,
            view: 'pageBreakPreview',
            topLeftCell: 'b2',
            state: 'veryHidden',
            colorId: 64,
            showRuler: false,
            showRowCol: false,
            zeroValues: true,
            fitToPage: true,
            showFormulas: true,
            hiddenColumns: true,
            filterUnique: true,
            outlineSymbols: false,
            pane: { xSplit: 2 },
            selection: { activeCell: 'B2' },
            showGridLines: undefined,
        });
        expect(v?.extLst[0]?.uri).toBe('v');
    });
    it.each([
        '',
        '<bad/>',
        '<customSheetView/>',
        view('') + view(''),
        view('<bad/>'),
        view('<selection/><pane/>'),
        view('<selection/><selection/>'),
        view('<pageMargins/>'),
        view('<pageSetup firstPageNumber="-1"/>'),
        view('<autoFilter/><printOptions/>'),
        view('<extLst/><rowBreaks/>'),
        ...[
            'scale="-1"',
            'scale="1.5"',
            'scale="4294967296"',
            'colorId="red"',
            'view="plain"',
            'state="none"',
            'printArea="no"',
        ].map((a) => view('', a)),
    ])('拒绝非法工作表视图 %s', (s) => {
        expect(() => parse(group(s))).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
    it('拒绝重复和乱序的容器', () => {
        const g = group(view(''));
        for (const body of [g + g, `${g}<sortState ref="A1"/>`, `<mergeCells/>${g}`])
            expect(() => parse(body)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
            );
    });
    it('左上角位置须为单个坐标', () => {
        expect(() => parse(group(view('', 'topLeftCell="A1:B2"')))).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', cellRef: 'A1:B2' }),
        );
    });
});

describe('筛选和排序的扩展列表', () => {
    function parse(body: string, ns = SPREADSHEET_NS) {
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${ns}" xmlns:p="urn:probe"><sheetData/>${body}</worksheet>`,
            ),
        );
    }

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])('按所属元素和顺序保留扩展 (%s)', (ns) => {
        const sheet = parse(
            `<autoFilter ref="A1:B8">
            <filterColumn colId="0"><extLst><ext uri=" col "><p:key p:id="7"/></ext></extLst></filterColumn>
            <filterColumn colId="1"><p:extLst/><filters><filter val="x"/></filters></filterColumn>
            <sortState ref="A2:B8"><sortCondition ref="A2:A8"/><extLst><ext uri="nested"><p:key/></ext></extLst></sortState>
            <extLst><ext uri="a"><p:first/></ext><ext uri="a"><p:second/></ext><ext><p:third/></ext></extLst>
        </autoFilter>
        <sortState ref="D1:D4"><extLst><ext uri="sheet"><p:key/></ext></extLst></sortState>`,
            ns,
        );
        const filter = sheet.autoFilter;
        const col = filter?.filterColumns[0]?.extLst[0];
        expect(col).toMatchObject({ type: 'unknown', uri: 'col' });
        expect(col?.node.child('key', 'urn:probe')?.attr('id', 'urn:probe')).toBe('7');
        expect(filter?.filterColumns[1]?.extLst).toEqual([]);
        expect(filter?.sortState?.extLst[0]?.uri).toBe('nested');
        expect(sheet.sortState?.extLst[0]?.uri).toBe('sheet');
        expect(filter?.extLst.map((e) => [e.uri, e.node.children()[0]?.name])).toEqual([
            ['a', 'first'],
            ['a', 'second'],
            [undefined, 'third'],
        ]);
        expect(sheet.extLst).toEqual([]);
    });

    it('空扩展列表也参与结构校验，且不占用排序键名额', () => {
        const keys = '<sortCondition ref="A2:A8"/>'.repeat(64);
        const sheet = parse(`<autoFilter><filterColumn colId="0"><extLst/></filterColumn>
            <sortState ref="A2:A8">${keys}<extLst/><p:extra/></sortState><extLst/><p:extra/></autoFilter>`);
        expect(sheet.autoFilter?.extLst).toEqual([]);
        expect(sheet.autoFilter?.filterColumns[0]?.extLst).toEqual([]);
        expect(sheet.autoFilter?.sortState?.extLst).toEqual([]);
        expect(sheet.autoFilter?.sortState?.sortConditions).toHaveLength(64);
    });

    it.each([
        '<autoFilter><extLst/><unknown/></autoFilter>',
        '<sortState ref="A1:A4"><extLst/><unknown/></sortState>',
        '<autoFilter><extLst/><extLst/></autoFilter>',
        '<autoFilter><extLst/><filterColumn colId="0"/></autoFilter>',
        '<autoFilter><extLst/><sortState ref="A1:A4"/></autoFilter>',
        '<autoFilter><filterColumn colId="0"><extLst/><extLst/></filterColumn></autoFilter>',
        '<autoFilter><filterColumn colId="0"><filters/><extLst/></filterColumn></autoFilter>',
        '<autoFilter><filterColumn colId="0"><extLst/><top10 val="3"/></filterColumn></autoFilter>',
        '<sortState ref="A1:A4"><extLst/><extLst/></sortState>',
        '<sortState ref="A1:A4"><extLst/><sortCondition ref="A1:A4"/></sortState>',
        '<sortState ref="A1:A4"><extLst><bad/></extLst></sortState>',
        '<autoFilter><extLst><bad/></extLst></autoFilter>',
        '<autoFilter><filterColumn colId="1"><extLst><bad/></extLst></filterColumn></autoFilter>',
    ])('拒绝重复、错序、互斥或子元素错误的声明 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
});

describe('工作表合并计算', () => {
    function parse(body: string, strict = false) {
        const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${ns}" xmlns:r="${rel}" xmlns:e="urn:other"><sheetData/>${body}</worksheet>`,
            ),
        ).dataConsolidate;
    }

    it('区分省略、空声明和显式默认值', () => {
        expect(parse('<e:dataConsolidate/>')).toBeUndefined();
        expect(parse('<dataConsolidate/>')).toStrictEqual({
            function: undefined,
            startLabels: undefined,
            leftLabels: undefined,
            topLabels: undefined,
            link: undefined,
            dataRefs: undefined,
        });
        expect(
            parse(
                '<dataConsolidate function="sum" startLabels="0" leftLabels="true" topLabels="false" link="0"><dataRefs/></dataConsolidate>',
            ),
        ).toStrictEqual({
            function: 'sum',
            startLabels: false,
            leftLabels: true,
            topLabels: false,
            link: false,
            dataRefs: { count: undefined, items: [] },
        });
    });

    it('保留 Strict 的来源顺序、重复项、计数和未解析的关系 ID', () => {
        const value = parse(
            `<dataConsolidate function="stdDevp" startLabels="1">
            <dataRefs count=" +02 ">
                <dataRef sheet="Q_x0020_1" ref="a1:b5" r:id="other"/>
                <e:dataRef/>
                <dataRef name="North_x005F_x0041_"/>
                <dataRef name="North_x005F_x0041_"/>
            </dataRefs>
        </dataConsolidate>`,
            true,
        );
        expect(value).toStrictEqual({
            function: 'stdDevp',
            startLabels: true,
            leftLabels: undefined,
            topLabels: undefined,
            link: undefined,
            dataRefs: {
                count: 2,
                items: [
                    { ref: 'a1:b5', sheet: 'Q 1', name: undefined, rId: 'other' },
                    { ref: undefined, sheet: undefined, name: 'North_x0041_', rId: undefined },
                    { ref: undefined, sheet: undefined, name: 'North_x0041_', rId: undefined },
                ],
            },
        });
    });

    it('接受外部名称和绝对区域，保持原文', () => {
        expect(
            parse(
                '<dataConsolidate><dataRefs count="0"><dataRef name="Sales" r:id="rId2"/><dataRef sheet="S" ref="$A$1"/></dataRefs></dataConsolidate>',
            )?.dataRefs,
        ).toMatchObject({
            count: 0,
            items: [
                { name: 'Sales', rId: 'rId2' },
                { sheet: 'S', ref: '$A$1' },
            ],
        });
    });

    it('仅 Transitional 允许 leftLabels', () => {
        expect(() => parse('<dataConsolidate leftLabels="0"/>', true)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });

    it.each([
        '<dataConsolidate/><dataConsolidate/>',
        '<dataConsolidate/><sortState ref="A1"/>',
        '<mergeCells/><dataConsolidate/>',
        '<dataConsolidate function="SUM"/>',
        '<dataConsolidate topLabels="yes"/>',
        '<dataConsolidate leftLabels="&#160;1"/>',
        '<dataConsolidate><dataRefs count="2&#160;"/></dataConsolidate>',
        '<dataConsolidate link="2"/>',
        '<dataConsolidate><dataRef name="n"/></dataConsolidate>',
        '<dataConsolidate><dataRefs/><dataRefs/></dataConsolidate>',
        '<dataConsolidate><dataRefs count="4294967296"/></dataConsolidate>',
        ...[
            '<bad/>',
            '<dataRef/>',
            '<dataRef ref="A1"/>',
            '<dataRef sheet="S"/>',
            '<dataRef name="n" sheet="S" ref="A1"/>',
            '<dataRef name="n" ref="A1"/>',
            '<dataRef name="n" sheet="S"/>',
            '<dataRef name="n" r:id=" "/>',
            '<dataRef name="n"><bad/></dataRef>',
        ].map((x) => `<dataConsolidate><dataRefs>${x}</dataRefs></dataConsolidate>`),
    ])('拒绝非法声明 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });

    it('指出来源区域的错误位置', () => {
        expect(() =>
            parse(
                '<dataConsolidate><dataRefs><dataRef sheet="S" ref="B2:A1"/></dataRefs></dataConsolidate>',
            ),
        ).toThrowError(
            expect.objectContaining({
                code: 'INVALID_CELL_REF',
                cellRef: 'B2:A1',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
});

describe('工作表模拟分析方案', () => {
    const input = '<inputCells r="a2" val=""/>';
    const scenario = `<scenario name="A">${input}</scenario>`;
    const scenarios = `<scenarios>${scenario}</scenarios>`;
    function read(body: string, ns: string = SPREADSHEET_NS) {
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${ns}" xmlns:f="urn:foreign"><sheetData/>${body}</worksheet>`,
            ),
        ).scenarios;
    }

    it('区分省略、空值与显式声明，忽略外部命名空间的同名元素', () => {
        expect(read('<f:scenarios/>')).toBeUndefined();
        expect(read(`<scenarios sqref="">${scenario}</scenarios>`)?.sqref).toBe('');
        expect(read(`<scenarios sqref=" ">${scenario}</scenarios>`)?.sqref).toBe(' ');
        expect(read(`<scenarios><f:scenario/>${scenario}</scenarios>`)).toStrictEqual({
            current: undefined,
            show: undefined,
            sqref: undefined,
            items: [
                {
                    name: 'A',
                    count: undefined,
                    locked: undefined,
                    hidden: undefined,
                    user: undefined,
                    comment: undefined,
                    inputCells: [
                        {
                            r: 'a2',
                            val: '',
                            deleted: undefined,
                            undone: undefined,
                            numFmtId: undefined,
                        },
                    ],
                },
            ],
        });
    });

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '保留顺序、声明数与索引，不解析引用或执行方案 (%s)',
        (ns) => {
            const result = read(
                `<scenarios current=" +01 " show="0" sqref="a2 B3:C4">
            <scenario name="A_x000A_B" count="3" locked="false" hidden=" 1 " user="U_x000D_" comment=" _x005F_x0041_ ">
                <f:inputCells/><inputCells r="a2" val=" 0012_x000A_" deleted="true" undone="0" numFmtId="4294967295"/>${input}
            </scenario>${scenario}</scenarios>`,
                ns,
            );
            expect(result).toMatchObject({
                current: 1,
                show: 0,
                sqref: 'a2 B3:C4',
                items: [
                    {
                        name: 'A\nB',
                        count: 3,
                        locked: false,
                        hidden: true,
                        user: 'U\r',
                        comment: ' _x0041_ ',
                        inputCells: [
                            {
                                r: 'a2',
                                val: ' 0012\n',
                                deleted: true,
                                undone: false,
                                numFmtId: 4294967295,
                            },
                            { r: 'a2', val: '' },
                        ],
                    },
                    { name: 'A' },
                ],
            });
            expect(read(`<scenarios current="42">${scenario}</scenarios>`, ns)?.current).toBe(42);
        },
    );

    it.each([
        scenarios + scenarios,
        `<autoFilter/>${scenarios}`,
        `${scenarios}<sheetProtection/>`,
        '<scenarios/>',
        '<scenarios><f:scenario/></scenarios>',
        '<scenarios><other/></scenarios>',
        `<scenarios>${scenario}${scenario.replace('name="A"', 'name="_x0041_"')}</scenarios>`,
        scenarios.replace(input, ''),
        scenarios.replace(input, '<other/>'),
        scenarios.replace('/>', '><other/></inputCells>'),
        scenarios.replace('name="A"', ''),
        scenarios.replace('r="a2"', ''),
        scenarios.replace('val=""', ''),
        scenarios.replace('name=', 'count="-1" name='),
        scenarios.replace('name=', 'locked="yes" name='),
        scenarios.replace('name=', 'hidden="2" name='),
        scenarios.replace('val=', 'deleted="False" val='),
        scenarios.replace('val=', 'undone="" val='),
        scenarios.replace('val=', 'numFmtId="4294967296" val='),
        scenarios.replace('<scenarios>', '<scenarios show="0.1">'),
        scenarios.replace('<scenarios>', '<scenarios current="&#160;1">'),
    ])('拒绝非法结构或属性 %s', (xml) => {
        expect(() => read(xml)).toThrow(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });

    it.each([
        ['r', 'A1:B2'],
        ['r', 'A0'],
        ['sqref', 'A1 B0'],
        ['sqref', 'A1\u00a0B2'],
    ])('非法 %s 引用保留错误上下文 %s', (key, value) => {
        const xml =
            key === 'r'
                ? scenarios.replace('a2', value)
                : scenarios.replace('<scenarios>', `<scenarios sqref="${value}">`);
        expect(() => read(xml)).toThrow(
            expect.objectContaining({
                code: 'INVALID_CELL_REF',
                path: '/xl/worksheets/sheet1.xml',
                cellRef: value,
            }),
        );
    });
});

describe.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])('工作表计算属性 %s', (ns) => {
    function parse(children: string) {
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${ns}" xmlns:x="urn:other">${children}</worksheet>`,
            ),
        ).sheetCalcPr;
    }

    it('区分省略元素、空声明和显式关闭，不读取外来同名元素或属性', () => {
        expect(parse('<sheetData/><x:sheetCalcPr fullCalcOnLoad="1"/>')).toBeUndefined();
        expect(parse('<sheetData/><sheetCalcPr/>')).toStrictEqual({ fullCalcOnLoad: undefined });
        expect(
            parse('<sheetData/><x:sheetCalcPr/><sheetCalcPr x:fullCalcOnLoad="1"/>'),
        ).toStrictEqual({ fullCalcOnLoad: undefined });
        expect(
            parse('<sheetData/><sheetCalcPr fullCalcOnLoad="0"/><sheetProtection/>'),
        ).toStrictEqual({ fullCalcOnLoad: false });
    });

    it.each([
        ['1', true],
        ['true', true],
        ['false', false],
        ['&#x9;0&#xD;&#xA; ', false],
    ] as const)('保留布尔值 %s', (raw, expected) => {
        expect(parse(`<sheetData/><sheetCalcPr fullCalcOnLoad="${raw}"/>`)).toStrictEqual({
            fullCalcOnLoad: expected,
        });
    });

    it.each([
        '<sheetCalcPr/><sheetData/>',
        '<sheetData/><sheetProtection/><sheetCalcPr/>',
        '<sheetData/><sheetCalcPr/><sheetCalcPr fullCalcOnLoad="1"/>',
        '<sheetData/><sheetCalcPr><calcPr/></sheetCalcPr>',
        '<sheetData/><sheetCalcPr fullCalcOnLoad=""/>',
        '<sheetData/><sheetCalcPr fullCalcOnLoad="yes"/>',
        '<sheetData/><sheetCalcPr fullCalcOnLoad="TRUE"/>',
        '<sheetData/><sheetCalcPr fullCalcOnLoad="&#160;true"/>',
    ])('拒绝位置、结构或布尔值错误的声明 %s', (xml) => {
        expect(() => parse(xml)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
                message: expect.stringContaining('sheetCalcPr'),
            }),
        );
    });
});

describe('工作表监视窗口 cellWatches', () => {
    const path = '/xl/worksheets/sheet1.xml';
    const watches = '<cellWatches><cellWatch r="B1"/></cellWatches>';
    function parse(body: string, ns = SPREADSHEET_NS) {
        const part = makeWorksheetPart(
            `<worksheet xmlns="${ns}" xmlns:x="urn:other">${body}</worksheet>`,
        );
        return parseWorksheetPart(part).cellWatches;
    }

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '按文件顺序保留单格地址原文和重复项 %s',
        (ns) => {
            expect(parse('<sheetData/><x:cellWatches/>', ns)).toEqual([]);
            const rel = ns === SPREADSHEET_NS ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS;
            const result = parse(
                `<sheetData/><customProperties><customPr xmlns:r="${rel}" name="p" r:id="rId1"/></customProperties>
            <cellWatches>
                <cellWatch r="d1"/><x:cellWatch r="A0"/>
                <cellWatch r="XFD1048576"/><cellWatch r="d1"><x:future/></cellWatch>
            </cellWatches><ignoredErrors><ignoredError sqref="B1"/></ignoredErrors>`,
                ns,
            );
            expect(result).toEqual([{ r: 'd1' }, { r: 'XFD1048576' }, { r: 'd1' }]);
        },
    );

    it.each([
        '<sheetData/><cellWatch r="A1"/>',
        '<sheetData/><cellWatches/>',
        '<sheetData/><cellWatches><x:cellWatch r="B1"/></cellWatches>',
        '<sheetData/><cellWatches><cellWatch/></cellWatches>',
        '<sheetData/><cellWatches><cellWatch x:r="B1"/></cellWatches>',
        '<sheetData/><cellWatches><cellWatch r=""/></cellWatches>',
        '<sheetData/><cellWatches><cellWatch r="B1"/><c/></cellWatches>',
        '<sheetData/><cellWatches><cellWatch r="B1"><c/></cellWatch></cellWatches>',
        `<sheetData/>${watches}${watches}`,
        `${watches}<sheetData/>`,
        `<sheetData/><ignoredErrors><ignoredError sqref="B1"/></ignoredErrors>${watches}`,
        `<sheetData/><smartTags/>${watches}`,
        `<sheetData/>${watches}<customProperties/>`,
        `<sheetData/>${watches}<printOptions/>`,
    ])('拒绝非法结构 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET', path }),
        );
    });

    it.each(['B0', '2', 'A01', ' B1', 'A1:B1', 'A1 B1', 'Sheet1!A1', '$B$1'])(
        '拒绝非单格地址 %s',
        (cellRef) => {
            expect(() =>
                parse(`<sheetData/><cellWatches><cellWatch r="${cellRef}"/></cellWatches>`),
            ).toThrowError(expect.objectContaining({ code: 'INVALID_CELL_REF', path, cellRef }));
        },
    );
});

describe('cell formula ST_Xstring decoding and bx attribute', () => {
    it('decodes ST_Xstring escapes in <f> and preserves optional bx boolean', () => {
        const ws = parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f bx="1">"A_x0041__x000A_B"</f></c><c r="B1"><f bx="0">1+1</f></c></row></sheetData></worksheet>`,
            ),
        );
        expect(ws.rows.get(1)?.cells.get(1)?.f).toMatchObject({
            bx: true,
            text: '"AA\nB"',
        });
        expect(ws.rows.get(1)?.cells.get(2)?.f).toMatchObject({
            bx: false,
            text: '1+1',
        });
        expect(() =>
            parseWorksheetPart(
                makeWorksheetPart(
                    `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><f bx="maybe">1+1</f></c></row></sheetData></worksheet>`,
                ),
            ),
        ).toThrowError(expect.objectContaining({ code: 'INVALID_CELL_VALUE', cellRef: 'A1' }));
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
    it('保留超长名称、同名控件和无符号形状编号，不按界面上限截断列表', () => {
        const name = 'A'.repeat(33);
        const entries = read(
            list(
                [0, 67098624, 4294967295]
                    .map((id) => control('', `shapeId="${id}" r:id="r" name="${name}"`))
                    .join(''),
            ),
        );
        expect(entries).toMatchObject(
            [0, 67098624, 4294967295].map((shapeId) => ({ name, shapeId })),
        );
        expect(read(list(control().repeat(65536)))).toHaveLength(65536);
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
            'shapeId="-1" r:id="r"',
            'shapeId="4294967296" r:id="r"',
            'shapeId="&#160;1" r:id="r"',
        ].map((a) => list(control('', a))),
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

describe('长文本筛选的兼容性分支', () => {
    const open = '<m:AlternateContent>';
    const end = '</m:AlternateContent>';
    const choice = (body: string) => `<m:Choice Requires="v">${body}</m:Choice>`;
    const wrap = (body: string) => open + choice(body) + end;
    const custom = '<v:customFilters><v:customFilter val="A"/></v:customFilters>';
    const namespace = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const val = '<v:filter val="X"/>';
    const fallback = '<m:Fallback/>';
    function parse(body: string, ns = SPREADSHEET_NS) {
        const part =
            makeWorksheetPart(`<worksheet xmlns="${ns}" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:v="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:p="urn:future">
            <sheetData/><autoFilter><filterColumn colId="0">${body}</filterColumn></autoFilter></worksheet>`);
        return parseWorksheetPart(part).autoFilter?.filterColumns[0];
    }

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '保留 Requires、各项省略值和空回退 %s',
        (ns) => {
            const col = parse(
                `${open}
            <m:Choice Requires="p v"><p:filter val="other"/></m:Choice>
            <m:Choice Requires=" v "><filters blank="0"><v:filter/><v:filter val="_x005F_x0041_"/></filters></m:Choice>
            ${choice('<v:customFilters and="0"><v:customFilter val="_x0041_"/></v:customFilters>')}
            ${fallback}${end}`,
                ns,
            );
            expect(col?.alternateContent?.choices).toMatchObject([
                {
                    requires: 'p v',
                    requiresNamespaces: ['urn:future', namespace],
                    filters: undefined,
                    customFilters: undefined,
                },
                {
                    requires: ' v ',
                    filters: { blank: false, filters: [{ val: undefined }, { val: '_x0041_' }] },
                },
                {
                    requires: 'v',
                    customFilters: {
                        and: false,
                        customFilters: [{ operator: undefined, val: 'A' }],
                    },
                },
            ]);
            expect(col?.alternateContent?.fallback).toStrictEqual({
                filters: undefined,
                customFilters: undefined,
            });
            expect(col?.filters).toBeUndefined();
            expect(col?.customFilters).toBeUndefined();
        },
    );

    it.each([SPREADSHEET_NS, SPREADSHEET_STRICT_NS])(
        '列级回退可声明标准筛选值或空白条件 %s',
        (ns) => {
            const column = (body: string) =>
                parse(
                    `${open}${choice(`<filters>${val}</filters>`)}<m:Fallback>${body}</m:Fallback>${end}`,
                    ns,
                )?.alternateContent?.fallback;
            expect(column('<filters blank="1"/>')).toMatchObject({
                filters: { blank: true, filters: [] },
                customFilters: undefined,
            });
            expect(column('<filters><filter val="B_x0020_C"/></filters>')).toMatchObject({
                filters: { blank: undefined, filters: [{ type: 'filter', val: 'B C' }] },
                customFilters: undefined,
            });
        },
    );

    it.each([
        [SPREADSHEET_NS, SPREADSHEET_STRICT_NS],
        [SPREADSHEET_STRICT_NS, SPREADSHEET_NS],
    ])('拒绝已识别分支混用宿主 %s 与 %s', (ns, other) => {
        const bad = `xmlns="${other}"`;
        const column = (body: string) =>
            `${open}${choice(custom)}<m:Fallback>${body}</m:Fallback>${end}`;
        for (const body of [
            wrap(`<filters ${bad}>${val}</filters>`),
            column(`<filters ${bad} blank="1"/>`),
            column(`<filters><filter ${bad}/></filters>`),
            column(`<customFilters><customFilter ${bad}/></customFilters>`),
            `<filters>${open}${choice(val)}<m:Fallback><filter ${bad}/></m:Fallback>${end}</filters>`,
        ]) {
            expect(() => parse(body, ns)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
            );
        }
    });

    it('按声明顺序保留直接项和多组分支，区分空回退与缺失回退', () => {
        const f = parse(`<filters><filter val="a"/>${wrap(val)}<filter val="b"/>
           ${open}${choice(val + val)}<m:Fallback/>${end}<filter val="a"/></filters>`)?.filters;
        const x = { type: 'filter', val: 'X' };
        expect(f?.filters).toStrictEqual([
            { type: 'filter', val: 'a' },
            {
                type: 'alternateContent',
                choices: [{ requires: 'v', requiresNamespaces: [namespace], filters: [x] }],
                fallback: undefined,
            },
            { type: 'filter', val: 'b' },
            {
                type: 'alternateContent',
                choices: [{ requires: 'v', requiresNamespaces: [namespace], filters: [x, x] }],
                fallback: { filters: [] },
            },
            { type: 'filter', val: 'a' },
        ]);
    });

    it('在 Choice 处解析前缀，不用未知的图标集条件代替文本筛选', () => {
        const alt = parse(
            wrap(custom).replace('Requires="v"', 'xmlns:p="urn:local" Requires="p v p"'),
        )?.alternateContent;
        expect(alt?.choices[0]?.requiresNamespaces).toEqual(['urn:local', namespace, 'urn:local']);
        expect(parse(wrap('<v:iconFilter iconSet="3Flags"/>'))?.alternateContent).toBeUndefined();
    });

    it('未建模的条件不占文本条件位置，也不按文本分支校验回退和顺序', () => {
        const icon = choice('<v:iconFilter iconSet="3Flags"/>');
        expect(
            parse(`${open}${icon}<m:Fallback><customFilters/></m:Fallback>${end}`)
                ?.alternateContent,
        ).toBeUndefined();
        expect(
            parse(wrap('<filters><filter val="B"/></filters>'))?.alternateContent,
        ).toBeUndefined();
        const future = wrap('<p:unknown/>');
        expect(
            parse(
                `<filters><dateGroupItem year="2020" dateTimeGrouping="year"/>${future}</filters>`,
            )?.filters?.filters,
        ).toEqual([]);
    });

    it('仅在识别出 x14 文本值时按值列表规则校验回退', () => {
        const future = '<m:Choice Requires="p"><p:futureDateGroup/></m:Choice>';
        const date =
            '<m:Fallback><dateGroupItem year="2020" dateTimeGrouping="year"/></m:Fallback>';
        const list = (branches: string) => `<filters>${open}${branches}${date}${end}</filters>`;
        expect(parse(list(future))?.filters?.filters).toEqual([]);
        expect(() => parse(list(choice(val) + future))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });

    it.each([65535, 65536])('按 ST_Xstring 保留 %i 个字符的 x14 普通值和自定义值', (length) => {
        const prefix = 'x'.repeat(length - 1);
        const raw = `${prefix}_x0041_`;
        const expected = `${prefix}A`;
        const list = parse(wrap(`<filters><v:filter val="${raw}"/></filters>`));
        expect(list?.alternateContent?.choices[0]?.filters?.filters).toEqual([
            { type: 'filter', val: expected },
        ]);
        const rule = parse(
            wrap(`<v:customFilters><v:customFilter val="${raw}"/></v:customFilters>`),
        );
        expect(rule?.alternateContent?.choices[0]?.customFilters?.customFilters[0]?.val).toBe(
            expected,
        );
    });

    it.each([
        open + end,
        wrap(custom).replace('Requires="v"', 'Requires="unbound"'),
        wrap(custom).replace('Requires="v"', 'Requires="xmlns"'),
        open + fallback + choice(custom) + end,
        open + choice(custom) + fallback + fallback + end,
        open + choice(custom) + fallback + choice(custom) + end,
        `${open}<m:Choice/>${end}`,
        `${open}<m:Choice Requires=" "/>${end}`,
        `${open}<m:Choice m:Requires="v"/>${end}`,
        `${open + choice(custom)}<m:Fallback Requires="v"/>${end}`,
        `<m:AlternateContent xml:space="preserve">${choice(custom)}${end}`,
        wrap(custom) + wrap(custom),
        `<filters/>${wrap(custom)}`,
        `${wrap(custom)}<extLst/>`,
        wrap(custom + custom),
        wrap(`${custom}<top10 val="1"/>`),
        wrap(`<filters>${val}<filter val="Beta"/></filters>`),
        wrap(`<filters>${val}<top10 val="1"/></filters>`),
        `${open}${choice(custom)}<m:Fallback><filters><top10 val="1"/></filters></m:Fallback>${end}`,
        `${open}${choice(custom)}<m:Fallback><filters>${val}</filters></m:Fallback>${end}`,
        `${open}${choice(custom)}<m:Fallback><filters/><filters/></m:Fallback>${end}`,
        `${open}${choice(custom)}<m:Fallback><filters/><customFilters><customFilter/></customFilters></m:Fallback>${end}`,
        `${open}${choice(custom)}<m:Fallback><customFilters><customFilter/></customFilters><filters/></m:Fallback>${end}`,
        `${open}${choice(custom)}<m:Fallback><customFilters><customFilter/></customFilters><top10 val="1"/></m:Fallback>${end}`,
        `<filters><dateGroupItem year="2020" dateTimeGrouping="year"/>${wrap(val)}</filters>`,
        `<filters>${wrap(`${val}<filter val="Beta"/>`)}</filters>`,
        wrap(`<filters>${val}</filters>${custom}`),
        wrap('<v:customFilters/>'),
        wrap('<v:customFilters><v:customFilter/><v:filter/></v:customFilters>'),
        wrap('<v:customFilters><v:customFilter><v:filter/></v:customFilter></v:customFilters>'),
        wrap('<filters><v:filter><v:filter/></v:filter></filters>'),
        `${open}${choice(custom)}<m:Fallback><filters><filter val="Beta">${val}</filter></filters></m:Fallback>${end}`,
        `${open}${choice(custom)}<m:Fallback><customFilters><customFilter>${val}</customFilter></customFilters></m:Fallback>${end}`,
        `<filters>${open}${choice(val)}<m:Fallback><filter>${val}</filter></m:Fallback>${end}</filters>`,
        `<filters>${wrap('<v:filter><v:filter/></v:filter>')}</filters>`,
        wrap('<v:customFilters><v:customFilter operator="other"/></v:customFilters>'),
        wrap(`<v:customFilters>${'<v:customFilter/>'.repeat(3)}</v:customFilters>`),
        `<filters>${open}${choice(val)}${fallback}${fallback}${end}</filters>`,
    ])('拒绝非法声明 %s', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });
});

describe('工作表区域声明的兼容写法', () => {
    function read(body: string) {
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/>${body}</worksheet>`,
            ),
        );
    }
    it.each(['2:3', 'A:A', '$A$2:$A$3'])('方案与合并计算的 %s 保留原文，不记诊断', (ref) => {
        const part =
            read(`<scenarios sqref="${ref}"><scenario name="S"><inputCells r="A2" val="1"/></scenario></scenarios>
            <dataConsolidate><dataRefs><dataRef sheet="S" ref="${ref}"/></dataRefs></dataConsolidate>`);
        expect(part.scenarios?.sqref).toBe(ref);
        expect(part.dataConsolidate?.dataRefs?.items[0]?.ref).toBe(ref);
        expect(part.diagnostics).toEqual([]);
    });
    it('混合区域接受 XML 1.0 空白分隔', () => {
        const part = read(
            '<conditionalFormatting sqref="A1&#9;B:B&#10;$C$2&#13;2:2"><cfRule priority="1"/></conditionalFormatting>',
        );
        expect(part.diagnostics).toEqual([]);
    });
    it.each([
        '<conditionalFormatting sqref="A1&#160;$B$2"><cfRule priority="1"/></conditionalFormatting>',
        '<conditionalFormatting sqref="A1&#160;B:B"><cfRule priority="1"/></conditionalFormatting>',
        '<conditionalFormatting sqref="B2:B3 ???"><cfRule priority="1"/></conditionalFormatting>',
        '<mergeCells><mergeCell ref="B:B"/></mergeCells>',
        '<mergeCells><mergeCell ref="1:2"/></mergeCells>',
        '<hyperlinks><hyperlink ref="$B:$B"/></hyperlinks>',
        '<dataConsolidate><dataRefs><dataRef sheet="S" ref="5:1"/></dataRefs></dataConsolidate>',
    ])('拒绝未支持的区域或坏项 %s', (body) => {
        expect(() => read(body)).toThrow(expect.objectContaining({ code: 'INVALID_CELL_REF' }));
    });
});

describe('工作表标准 sqref 的整行与整列简写', () => {
    const elements = ['protectedRange', 'dataValidation', 'ignoredError'];
    function xml(sqref: string, names = elements) {
        const blocks = names.map(
            (name) =>
                `<${name}s><${name} ${name === 'protectedRange' ? 'name="InputArea"' : ''} sqref="${sqref}"/></${name}s>`,
        );
        return `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/>${blocks.join('')}</worksheet>`;
    }
    it.each(['B:B', '3:5', ' A1  B:B 3:5 ', '$A$2:$A$4', 'B:B $A$2:$A$4'])(
        '保留 %s，不记诊断',
        (sqref) => {
            const ws = parseWorksheetPart(makeWorksheetPart(xml(sqref)));
            expect(ws.protectedRanges?.[0]?.sqref).toBe(sqref);
            expect(ws.dataValidations?.dataValidations[0]?.sqref).toBe(sqref);
            expect(ws.ignoredErrors?.[0]?.sqref).toBe(sqref);
            expect(ws.diagnostics).toEqual([]);
        },
    );
    it.each(elements)('%s 拒绝非 XML 空白作为列表分隔符', (name) => {
        expectError(xml('A1&#160;$B$2', [name]), 'INVALID_CELL_REF');
        expectError(xml('A1&#160;B:B', [name]), 'INVALID_CELL_REF');
    });
    it('完整区域不记诊断', () => {
        expect(
            parseWorksheetPart(makeWorksheetPart(xml('B1:B1048576 A3:XFD5'))).diagnostics,
        ).toEqual([]);
    });
    it('标准数据验证的 sqref 属性仍拒绝 #REF!', () => {
        expectError(xml('#REF!', ['dataValidation']), 'INVALID_CELL_REF');
    });
    it.each(elements)('%s 拒绝含非法项的列表', (name) => {
        for (const bad of [
            '0:1',
            '1:1048577',
            'A:XFE',
            '5:3',
            'C:A',
            'B',
            '3',
            '$B:$B',
            '01:02',
            'A::C',
        ]) {
            expectError(xml(`A1 B:B ${bad}`, [name]), 'INVALID_CELL_REF');
        }
    });
});

describe('工作表自定义属性', () => {
    const entry = '<customPr name="_x0041_" r:id="p"/>';
    const group = (body = entry) => `<customProperties>${body}</customProperties>`;
    const parse = (body: string, strict = false) => {
        const x = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const other = strict ? SPREADSHEET_NS : SPREADSHEET_STRICT_NS;
        const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
        const otherRel = strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS;
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${x}" xmlns:r="${rel}" xmlns:y="${other}" xmlns:o="${otherRel}" xmlns:v="urn:other" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">${body}</worksheet>`,
            ),
        );
    };
    it.each([false, true])('按声明顺序保留名称、空字符串和重复关系，Strict=%s', (strict) => {
        const items = `${entry}<customPr name=" A " r:id="p"/><customPr name="" r:id=""/><customPr name="_x005F_x0041_" r:id=" q "/>`;
        const data = parse(
            `<sheetData/><rowBreaks/><colBreaks/>${group(items)}<cellWatches><cellWatch r="A1"/></cellWatches>`,
            strict,
        );
        expect(data.customProperties).toEqual([
            { name: 'A', rId: 'p' },
            { name: ' A ', rId: 'p' },
            { name: '', rId: '' },
            { name: '_x0041_', rId: ' q ' },
        ]);
        expect(parse('<sheetData/><v:customProperties/>', strict).customProperties).toEqual([]);
    });
    it.each([false, true])('不按名称归并属性或推断语言区域，Strict=%s', (strict) => {
        const names = ['Market', 'market', 'Market', 'Σ', 'ς'];
        const body = names.map((name, i) => `<customPr name="${name}" r:id="p${i}"/>`).join('');
        const data = parse(`<sheetData/>${group(body)}`, strict);
        expect(data.customProperties).toEqual(names.map((name, i) => ({ name, rId: `p${i}` })));
    });
    it('非常规替代位置留给所属工作表的 XML Tree', () => {
        const alt = `<mc:AlternateContent><mc:Choice Requires="v">${entry}</mc:Choice><mc:Fallback/></mc:AlternateContent>`;
        const part = parse(`<sheetData/>${group(alt)}`);
        expect(part.customProperties).toEqual([]);
        expect(part.xmlDocument().root.rawStr()).toContain(alt);
    });
    it.each([
        group(),
        `<sheetData/>${entry}`,
        `<sheetData/>${group()}${group()}`,
        `<sheetData/>${group()}<rowBreaks/>`,
        `<sheetData/><ignoredErrors/>${group()}`,
        `<sheetData/><cellWatches><cellWatch r="A1"/></cellWatches>${group()}`,
        '<sheetData/><y:customProperties/>',
        `<sheetData/><mc:AlternateContent><mc:Choice Requires="v"><controls><control shapeId="1" r:id="c"/></controls></mc:Choice></mc:AlternateContent>${group()}`,
        ...[
            '',
            '<bad/>',
            '<v:customPr/>',
            '<y:customPr name="a" r:id="p"/>',
            '<customPr r:id="p"/>',
            '<customPr name="a"/>',
            '<customPr name="a" o:id="p"/>',
            '<customPr name="a" r:id="p" o:id="z"/>',
            '<customPr name="a" r:id="p"><child/></customPr>',
            '<customPr name="x" r:id="p">inline</customPr>',
            '<customPr name="x" r:id="p"> </customPr>',
        ].map((body) => `<sheetData/>${group(body)}`),
    ])('拒绝结构、命名空间和必填属性错误 %#', (body) => {
        for (const strict of [false, true])
            expect(() => parse(body, strict)).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_WORKSHEET',
                    path: '/xl/worksheets/sheet1.xml',
                }),
            );
    });
});

describe('工作表 OLE 对象', () => {
    const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const strictXdr = 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing';
    function read(body: string, strict = false) {
        const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
        const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
        return parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${ns}" xmlns:d="${strict ? strictXdr : xdr}" xmlns:m="${mc}" xmlns:r="${rel}" xmlns:v="urn:v"><sheetData/>${body}</worksheet>`,
            ),
        );
    }
    const list = (body: string) => `<oleObjects>${body}</oleObjects>`;
    const item = (body = '', attrs = 'shapeId="1025" r:id="obj"') =>
        `<oleObject ${attrs}>${body}</oleObject>`;
    const alt = (body: string, tail = '') =>
        `<m:AlternateContent><m:Choice Requires="v">${body}</m:Choice>${tail}</m:AlternateContent>`;
    const marker =
        '<d:col>1</d:col><d:colOff>-2pt</d:colOff><d:row>0</d:row><d:rowOff>10</d:rowOff>';
    const anchor = `<anchor moveWithCells="1"><from>${marker}</from><to>${marker}</to></anchor>`;
    const props = `<objectPr r:id="preview" defaultSize="0" print="1" uiObject="0" disabled="false" locked="1" autoFill="0" autoLine="1" autoPict="0" macro="A_x0020_B" altText="a_x000D_b" dde="1">${anchor}</objectPr>`;
    it.each([false, true])('对象、预览与锚点独立声明，Strict=%s', (strict) => {
        const sheet = read(
            list(
                item(
                    props,
                    'shapeId="0" progId="a_x0041_" r:id="obj" dvAspect="DVASPECT_ICON" autoLoad="0"',
                ) +
                    item('', 'shapeId="4294967295" link="A_x0020_B" oleUpdate="OLEUPDATE_ONCALL"') +
                    item(),
            ),
            strict,
        );
        expect(sheet.oleObjects).toMatchObject([
            {
                type: 'oleObject',
                shapeId: 0,
                progId: 'a_x0041_',
                rId: 'obj',
                dvAspect: 'DVASPECT_ICON',
                autoLoad: false,
                objectPr: {
                    rId: 'preview',
                    defaultSize: false,
                    print: true,
                    uiObject: false,
                    disabled: false,
                    locked: true,
                    autoFill: false,
                    autoLine: true,
                    autoPict: false,
                    macro: 'A B',
                    altText: 'a\rb',
                    dde: true,
                    anchor: {
                        moveWithCells: true,
                        sizeWithCells: undefined,
                        from: {
                            namespace: strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS,
                            col: 1,
                            colOff: '-2pt',
                        },
                        to: { row: 0, rowOff: 10 },
                    },
                },
            },
            { shapeId: 4294967295, link: 'A B', oleUpdate: 'OLEUPDATE_ONCALL', rId: undefined },
            {
                shapeId: 1025,
                objectPr: undefined,
                dvAspect: undefined,
                autoLoad: undefined,
                oleUpdate: undefined,
            },
        ]);
        const schema = props.replaceAll(/<(\/?)(from|to)>/g, '<$1d:$2>');
        expect(read(list(item(schema)), strict).oleObjects[0]).toMatchObject({
            objectPr: { anchor: { from: { namespace: strict ? strictXdr : xdr } } },
        });
    });
    it('Office 变体属性独立保留，不覆盖标准属性', () => {
        expect(
            read(
                list(
                    item(
                        '',
                        'shapeId="1" ObjectID="ID" Type="Embed" DrawAspect="Icon" dvAspect="DVASPECT_CONTENT"',
                    ),
                ),
            ).oleObjects[0],
        ).toMatchObject({
            objectId: 'ID',
            objectType: 'Embed',
            drawAspect: 'Icon',
            dvAspect: 'DVASPECT_CONTENT',
        });
    });
    it('分别保存列表与对象分支，工作表同一分支中的控件不丢失', () => {
        const nested = alt(item(props), `<m:Fallback>${item()}</m:Fallback>`).replace(
            'Requires="v"',
            'xmlns:v="urn:local" Requires="v v"',
        );
        const controls = '<controls><control shapeId="2" r:id="ctl"/></controls>';
        const sheet = read(alt(list(nested) + controls, '<m:Choice Requires="d"/><m:Fallback/>'));
        expect(sheet.oleObjects).toMatchObject([
            {
                type: 'alternateContent',
                scope: 'oleObjects',
                choices: [
                    {
                        requires: 'v',
                        requiresNamespaces: ['urn:v'],
                        oleObjects: [
                            {
                                type: 'alternateContent',
                                scope: 'oleObject',
                                choices: [
                                    {
                                        requires: 'v v',
                                        requiresNamespaces: ['urn:local', 'urn:local'],
                                        oleObjects: [{ rId: 'obj', objectPr: { rId: 'preview' } }],
                                    },
                                ],
                                fallback: { oleObjects: [{ rId: 'obj', objectPr: undefined }] },
                            },
                        ],
                    },
                    { requires: 'd', oleObjects: [] },
                ],
                fallback: { oleObjects: [] },
            },
        ]);
        expect(sheet.controls).toMatchObject([
            {
                scope: 'controls',
                choices: [{ controls: [{ rId: 'ctl' }] }, { controls: [] }],
                fallback: { controls: [] },
            },
        ]);
        expect(read(alt(controls)).oleObjects).toEqual([]);
        expect(read(alt(list(item()))).controls).toEqual([]);
        expect(read(alt(list(item()))).oleObjects[0]).toMatchObject({ fallback: undefined });
        expect(read('<v:oleObjects/>').oleObjects).toEqual([]);
    });
    it('对象与工作表列表共用分支深度上限', () => {
        let entry = item();
        for (let depth = 0; depth < 31; depth++) entry = alt(entry);
        expect(read(alt(list(entry))).oleObjects).toHaveLength(1);
        expect(() => read(alt(list(alt(entry))))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
    it('兼容性分支中原有控件读取不受 OLE 声明的命名空间限制影响', () => {
        const body = alt(
            `<controls xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><control shapeId="1" r:id="c"/></controls><oleObjects xmlns="${SPREADSHEET_STRICT_NS}"><oleObject shapeId="1"/></oleObjects>`,
        );
        const sheet = read(body);
        expect(sheet.controls).toMatchObject([{ choices: [{ controls: [{ rId: 'c' }] }] }]);
        expect(sheet.oleObjects).toEqual([]);
    });

    const ctl = '<controls><control shapeId="2" r:id="ctl"/></controls>';
    const either = alt(list(item()), `<m:Fallback>${list(item())}</m:Fallback>`);
    it('同一列表的互斥分支不累加，保留空回退', () => {
        const sequence = `<picture r:id="p"/>${list(item())}${ctl}`;
        expect(read(alt(sequence, `<m:Fallback>${sequence}</m:Fallback>`)).oleObjects).toHaveLength(
            1,
        );
        expect(read(either).oleObjects).toHaveLength(1);
        expect(read(list(alt(item(), '<m:Fallback/>'))).oleObjects[0]).toMatchObject({
            fallback: { oleObjects: [] },
        });
        expect(read(list(alt('', '<m:Fallback/>') + item())).oleObjects).toHaveLength(2);
    });
    it.each([
        list(item()) + alt(`<picture r:id="p"/>${ctl}`),
        alt('<extLst/>') + list(item()),
        alt('<tableParts/>') + either,
        alt(alt('', '<m:Fallback><extLst/></m:Fallback>')) + list(item()),
        alt(list(item()) + alt('<picture r:id="p"/>')),
        list(alt('', '<m:Fallback/>')),
        list(alt(alt(''))),
        list(item()) + either,
        either + list(item()),
        alt(list(item()) + either),
        ctl + list(item()),
        alt(ctl + list(item())),
        ctl + either,
        `<extLst/>${list(item())}`,
        `${either}<picture r:id="p"/>`,
        item(),
        alt(item()),
        list(''),
        list('<v:oleObject/>'),
        list('<unexpected/>'),
        list(item()) + list(item()),
        alt(list(item()) + list(item())),
        alt(list(item())).replace('Requires="v"', 'Requires="missing"'),
        list(alt(item(), '<m:Fallback><oleObject/></m:Fallback>')),
        list(alt(item(), item())),
        list('<m:AlternateContent/>'),
        alt('<v:unrelated/>', list(item())),
        ...[
            '',
            'shapeId="-1"',
            'shapeId="4294967296"',
            'shapeId="1" r:id=" "',
            'shapeId="1" dvAspect="Icon"',
            'shapeId="1" autoLoad="on"',
            'shapeId="1" oleUpdate="always"',
        ].map((a) => list(item('', a))),
        ...[
            '<other/>',
            '<objectPr/>',
            props + props,
            props.replace(anchor, anchor + anchor),
            props.replace('dde="1"', 'dde="yes"'),
            props.replace('preview', ' '),
            props.replace('</from>', '</from><bad/>'),
            props.replace('d:row>0', 'd:row>-1'),
        ].map((body) => list(item(body))),
    ])('拒绝已识别分支中的结构或词法错误 %#', (body) => {
        expect(() => read(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });

    it('未实测前保留非 XSD 属性 DrawAspect 与 Type 的原文', () => {
        const entry = read(list(item('', 'shapeId="1" Type="embed" DrawAspect="custom"')))
            .oleObjects[0];
        expect(entry).toMatchObject({
            type: 'oleObject',
            objectType: 'embed',
            drawAspect: 'custom',
        });
    });
});

describe('工作表视图的透视选区', () => {
    const area =
        '<pivotArea dataOnly="0" labelOnly="1"><references count="1"><reference field="0" count="0"/></references></pivotArea>';
    const pivot = (attrs = '', body = area) => `<pivotSelection ${attrs}>${body}</pivotSelection>`;
    const view = (children: string, strict = false) =>
        parseWorksheetPart(
            makeWorksheetPart(
                `<worksheet xmlns="${strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS}" xmlns:q="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><sheetViews><sheetView workbookViewId="0">${children}</sheetView></sheetViews><sheetData/></worksheet>`,
            ),
        );

    it.each([false, true])(
        '普通选区与透视选区各可写四次，按各自声明顺序保留，Strict=%s',
        (strict) => {
            const attrs =
                'pane="bottomRight" showHeader="true" label="1" data="false" extendable="0" count="2" axis="axisCol" dimension="0" start="2" min="0" max="2" activeRow="4" activeCol="1" previousRow="1048576" previousCol="16384" click=" +1 " q:id="rId1"';
            const s = view(
                `<pane/>${'<selection/>'.repeat(4)}${pivot(attrs)}${pivot('axis="axisPage"')}${pivot('axis="axisValues" count="-0"')}${pivot()}<extLst/>`,
                strict,
            ).sheetViews[0];
            expect(s?.selections).toHaveLength(4);
            expect(s?.pivotSelections.map((x) => x.axis)).toEqual([
                'axisCol',
                'axisPage',
                'axisValues',
                undefined,
            ]);
            expect(s?.pivotSelections[0]).toMatchObject({
                pane: 'bottomRight',
                showHeader: true,
                label: true,
                data: false,
                extendable: false,
                count: 2,
                dimension: 0,
                start: 2,
                min: 0,
                max: 2,
                activeRow: 4,
                activeCol: 1,
                previousRow: 1048576,
                previousCol: 16384,
                click: 1,
                rId: 'rId1',
                pivotArea: {
                    dataOnly: false,
                    labelOnly: true,
                    references: { count: 1, items: [{ field: 0, count: 0, x: [] }] },
                },
            });
            expect(s?.pivotSelections[2]?.count).toBe(0);
            expect(s?.pivotSelections[3]).toMatchObject({
                rId: undefined,
                pane: undefined,
                count: undefined,
                label: undefined,
            });
        },
    );
    it.each([false, true])('拒绝另一版的关系 ID，Strict=%s', (strict) => {
        const foreign = `xmlns:t="${strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS}" t:id="wrong"`;
        for (const attrs of [foreign, `${foreign} q:id="right"`]) {
            expect(() => view(pivot(attrs), strict)).toThrowError(
                expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
            );
        }
    });
    it.each([false, true])('区域、列表与引用使用和透视选区一致的整数词法，Strict=%s', (strict) => {
        const ext = (uri: string) =>
            `<extLst><ext uri="${uri}"><v xmlns="urn:test">${uri}</v></ext></extLst>`;
        const nested = `<pivotArea fieldPosition="-0"><references count="-00"><reference field="-0" count="-0"><x v=" -0 "/>${ext('ref')}</reference></references>${ext('area')}</pivotArea>`;
        const parsed = view(pivot('count="-0"', nested), strict).sheetViews[0]?.pivotSelections[0]
            ?.pivotArea;
        expect(parsed).toMatchObject({
            fieldPosition: 0,
            references: { count: 0, items: [{ field: 0, count: 0, x: [{ v: 0 }] }] },
        });
        expect(parsed?.extLst[0]?.uri).toBe('area');
        expect(parsed?.extLst[0]?.node.child('v', 'urn:test')?.text()).toBe('area');
        const ref = parsed?.references?.items[0]?.extLst[0];
        expect(ref?.uri).toBe('ref');
        expect(ref?.node.child('v', 'urn:test')?.text()).toBe('ref');
    });
    it.each([
        'fieldPosition="-1"',
        'fieldPosition="4294967296"',
        'fieldPosition="&#160;1"',
        'field="&#160;1"',
        'dataOnly="true&#160;"',
    ])('区域拒绝非法词法 %s', (attrs) => {
        expect(() => view(pivot('', `<pivotArea ${attrs}/>`))).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
    it('透视选区只在替代分支中声明字段引用时不展开', () => {
        const alt =
            '<mc:AlternateContent><mc:Choice Requires="q"><reference field="1"/></mc:Choice></mc:AlternateContent>';
        const part = view(
            pivot('', `<pivotArea><references count="1">${alt}</references></pivotArea>`),
        );
        expect(part.sheetViews[0]?.pivotSelections[0]?.pivotArea?.references).toEqual({
            count: 1,
            items: [],
        });
        expect(part.xmlDocument().root.rawStr()).toContain(alt);
    });
    it('替代分支不展开为直接选区或区域', () => {
        const alt =
            '<mc:AlternateContent><mc:Choice Requires="q"><pivotArea/></mc:Choice></mc:AlternateContent>';
        const outer = alt.replace('<pivotArea/>', pivot('q:id="other"'));
        const part = view(outer + pivot('id="unqualified"', alt));
        expect(part.sheetViews[0]?.pivotSelections).toHaveLength(1);
        expect(part.xmlDocument().root.rawStr()).toContain(outer);
        expect(part.sheetViews[0]?.pivotSelections).toMatchObject([
            { rId: undefined, pivotArea: undefined },
        ]);
        expect(part.xmlDocument().root.rawStr()).toContain(alt);
    });
    it.each([
        pivot().repeat(5),
        `${pivot()}<selection/>`,
        `${pivot()}<pane/>`,
        `<extLst/>${pivot()}`,
        pivot('', ''),
        pivot('', area + area),
        pivot('', '<other/>'),
        pivot('', '<pivotArea xmlns=""/>'),
        pivot('', '<pivotArea><references/></pivotArea>'),
        pivot('pane="left"'),
        pivot('axis="axisValue"'),
        pivot('showHeader="yes"'),
        pivot('click="1.1"'),
        pivot('min="-1"'),
        pivot('dimension="4294967296"'),
        pivot('activeRow="&#160;4"'),
    ])('错误定位到工作表 %#', (body) => {
        expect(() => view(body)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_WORKSHEET',
                path: '/xl/worksheets/sheet1.xml',
            }),
        );
    });

    it('未实测前按 XSD 宽口径保留 MS-OI29500 较窄约束下的声明', () => {
        const result = view(
            pivot(
                'label="1" data="true"',
                '<pivotArea labelOnly="1" field="-3" cacheIndex="1" fieldPosition="256"/>',
            ),
        ).sheetViews[0];
        expect(result?.pivotSelections[0]).toMatchObject({
            label: true,
            data: true,
            pivotArea: {
                dataOnly: undefined,
                labelOnly: true,
                field: -3,
                cacheIndex: true,
                fieldPosition: 256,
            },
        });
    });
});

it.each(['worksheet', 'sheetData', 'row', 'c'])(
    '从 %s 继承 xml:space，保留 v 和内联文本原文',
    (element) => {
        const xml = `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row>
        <c t="str"><v> a&#13;</v></c>
        <c t="inlineStr"><is><r><t> b </t></r></is></c>
        <c t="str"><v xml:space="default"> c </v></c>
        <c t="inlineStr"><is xml:space="default"><t> d </t></is></c>
        <c t="str"/>
    </row></sheetData></worksheet>`.replaceAll(`<${element}`, `<${element} xml:space="preserve"`);
        const cells = parseWorksheetPart(makeWorksheetPart(xml)).rows.get(1)?.cells;
        expect(cells?.get(1)).toMatchObject({ v: ' a\r', vPreserveSpace: true });
        expect(cells?.get(2)?.is?.r[0]).toMatchObject({ t: ' b ', preserveSpace: true });
        expect(cells?.get(3)).toMatchObject({ v: ' c ', vPreserveSpace: false });
        expect(cells?.get(4)?.is).toMatchObject({ t: ' d ', preserveSpace: false });
        expect(cells?.get(5)?.vPreserveSpace).toBeUndefined();
    },
);
