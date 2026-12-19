import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { XlsxError, openWorkbook } from '../../../src/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function zipFiles(entries: Record<string, string>): Uint8Array {
    return zipSync(Object.fromEntries(Object.entries(entries).map(([k, v]) => [k, strToU8(v)])));
}

function workbookWithSheetData(body: string) {
    const bytes = zipFiles({
        '[Content_Types].xml': `<Types xmlns="${CT_NS}">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
        </Types>`,
        '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
        'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
        'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
        'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/>${body}</worksheet>`,
    });
    return openWorkbook(bytes);
}

describe('第三方 XLSX 非标兼容与 PartDiagnostic（#179 / #177 #2）', () => {
    it.each(['A$1:A$1048576', '$A$1:$B$5 C$2:$D$4', 'A1  B$2 C3'])(
        '条件格式保留 %s 原文并按属性聚合一条诊断',
        (sqref) => {
            const wb = workbookWithSheetData(
                `<conditionalFormatting sqref="${sqref}"><cfRule priority="1"/></conditionalFormatting>`,
            );
            const part = wb.worksheetAt(0)?.parts.worksheet;
            expect(part?.conditionalFormattings[0]?.sqref).toBe(sqref);
            expect(part?.diagnostics).toEqual([
                {
                    code: 'INVALID_VALUE',
                    path: '/xl/worksheets/sheet1.xml',
                    message: expect.any(String),
                    element: 'conditionalFormatting',
                    attribute: 'sqref',
                    rawValue: sqref,
                },
            ]);
            expect(wb.diagnostics()).toEqual(part?.diagnostics);
        },
    );

    it.each(['', '   ', 'A1$:A$5', 'A1$:A5', '$$A1:B2', 'A$01:B2', '$B1:A2', 'A$5:A1', 'A$1 B2$'])(
        '拒绝非法条件格式区域列表 %s',
        (sqref) => {
            const wb = workbookWithSheetData(
                `<conditionalFormatting sqref="${sqref}"><cfRule priority="1"/></conditionalFormatting>`,
            );
            expect(() => wb.worksheets()).toThrowError(
                expect.objectContaining({ code: 'INVALID_CELL_REF' }),
            );
        },
    );

    it('放行 <autoFilter ref> 中的绝对引用 $ 标记并保留原文与 INVALID_VALUE 诊断', () => {
        const wb = workbookWithSheetData('<autoFilter ref="$A$1:$H$1517"/>');
        const ws = wb.worksheetAt(0);
        expect(ws?.parts.worksheet.autoFilter?.ref).toBe('$A$1:$H$1517');
        expect(ws?.parts.worksheet.diagnostics).toEqual([
            expect.objectContaining({
                code: 'INVALID_VALUE',
                element: 'autoFilter',
                attribute: 'ref',
                path: '/xl/worksheets/sheet1.xml',
                rawValue: '$A$1:$H$1517',
            }),
        ]);
        expect(wb.diagnostics()).toEqual(ws?.parts.worksheet.diagnostics);
    });

    it.each([
        ['3:5', 'A3:A5'],
        ['3:3', 'A3:A3'],
        ['A:C', 'A1:A5'],
        ['1:1048576', 'A1'],
        ['a:xfd', 'A1'],
    ])('枚举工作表时保留排序区域 %s 并聚合诊断', (ref, key) => {
        const wb = workbookWithSheetData(
            `<sortState ref="${ref}"><sortCondition ref="${key}"/></sortState>`,
        );
        expect(wb.sheets()).toHaveLength(1);
        const part = wb.worksheets()[0]?.parts.worksheet;
        expect(part?.sortState).toMatchObject({ ref, sortConditions: [{ ref: key }] });
        expect(part?.diagnostics).toMatchObject([
            {
                code: 'INVALID_VALUE',
                element: 'sortState',
                attribute: 'ref',
                path: '/xl/worksheets/sheet1.xml',
                rawValue: ref,
            },
        ]);
        expect(wb.diagnostics()).toEqual(part?.diagnostics);
    });

    it('普通排序区域仍规范化大写且无诊断', () => {
        const wb = workbookWithSheetData('<sortState ref="a3:xfd5"/>');
        expect(wb.worksheetAt(0)?.parts.worksheet.sortState?.ref).toBe('A3:XFD5');
        expect(wb.diagnostics()).toEqual([]);
    });

    it.each(['5:3', '0:5', '3:1048577', '03:5', 'C:A', 'A:XFE', 'A:5', '3', 'A:C:D', '$A:$C'])(
        '拒绝非法排序区域 %s',
        (ref) => {
            const wb = workbookWithSheetData(`<sortState ref="${ref}"/>`);
            expect(() => wb.worksheets()).toThrowError(
                expect.objectContaining({ code: 'INVALID_CELL_REF' }),
            );
        },
    );

    it.each(['3:5', 'A:C'])('排序条件不接受整行或整列 %s', (ref) => {
        const wb = workbookWithSheetData(
            `<sortState ref="A3:XFD5"><sortCondition ref="${ref}"/></sortState>`,
        );
        expect(() => wb.worksheets()).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF' }),
        );
    });

    it('放行 PivotTable <location ref> 中的绝对引用 $ 标记并保留原文与 INVALID_VALUE 诊断', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
            'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`,
            'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="PivotTable1" cacheId="0" dataCaption="Values"><location ref="$A$3:$I$9" firstHeaderRow="1" firstDataRow="3" firstDataCol="1"/></pivotTableDefinition>`,
        });

        const wb = openWorkbook(bytes);
        const pt = wb.worksheetAt(0)?.parts.pivotTables()[0];
        expect(pt?.location.ref).toBe('$A$3:$I$9');
        expect(pt?.diagnostics).toEqual([
            expect.objectContaining({
                code: 'INVALID_VALUE',
                element: 'location',
                attribute: 'ref',
                path: '/xl/pivotTables/pivotTable1.xml',
                rawValue: '$A$3:$I$9',
            }),
        ]);
        expect(wb.diagnostics()).toEqual(pt?.diagnostics);
    });

    it('仍拒绝 <autoFilter ref> 与 PivotTable <location ref> 中的非法 $ 写法、倒置与前导零行号', () => {
        for (const badRef of [
            '$$A$1:$B$2',
            '$A$5:$A$1',
            '$A:$B',
            '$A$1$:$B$2',
            '$A$0:$B$2',
            '$A$01:$B$2',
        ]) {
            const wsBytes = zipFiles({
                '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
                'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
                'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/><autoFilter ref="${badRef}"/></worksheet>`,
            });
            expect(() => openWorkbook(wsBytes).worksheetAt(0)).toThrowError(
                expect.objectContaining({ name: 'XlsxError', code: 'INVALID_CELL_REF' }),
            );

            const ptBytes = zipFiles({
                '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
                'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
                'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`,
                'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="PT" cacheId="0" dataCaption="V"><location ref="${badRef}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/></pivotTableDefinition>`,
            });
            expect(() => openWorkbook(ptBytes).worksheetAt(0)?.parts.pivotTables()).toThrowError(
                expect.objectContaining({ name: 'XlsxError', code: 'INVALID_PIVOT_TABLE' }),
            );
        }
    });

    it('表格、自定义工作表视图与透视表高级筛选的 <autoFilter ref> 均正确归属各自 Part 诊断并经 wb.diagnostics() 聚合', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheetData/>
                <customSheetViews>
                    <customSheetView guid="{11111111-1111-1111-1111-111111111111}">
                        <autoFilter ref="$A$1:$B$5"/>
                    </customSheetView>
                </customSheetViews>
                <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
            </worksheet>`,
            'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/pivotTable" Target="../pivotTables/pivotTable1.xml"/>
            </Relationships>`,
            'xl/tables/table1.xml': `<table xmlns="${SPREADSHEET_NS}" id="1" name="T1" displayName="T1" ref="A1:B5">
                <autoFilter ref="$A$1:$B$5"/>
                <tableColumns count="2"><tableColumn id="1" name="C1"/><tableColumn id="2" name="C2"/></tableColumns>
            </table>`,
            'xl/pivotTables/pivotTable1.xml': `<pivotTableDefinition xmlns="${SPREADSHEET_NS}" name="PT" cacheId="0" dataCaption="V">
                <location ref="A1:B5" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>
                <filters count="1">
                    <filter fld="0" type="captionEqual" id="1"><autoFilter ref="$A$1:$B$5"/></filter>
                </filters>
            </pivotTableDefinition>`,
        });

        const wb = openWorkbook(bytes);
        const ws = wb.worksheetAt(0);
        const table = ws?.parts.tables()[0];
        const pt = ws?.parts.pivotTables()[0];

        expect(ws?.parts.worksheet.customSheetViews[0]?.autoFilter?.ref).toBe('$A$1:$B$5');
        expect(table?.autoFilter?.ref).toBe('$A$1:$B$5');
        expect(pt?.filters?.filters[0]?.autoFilter.ref).toBe('$A$1:$B$5');
        expect(
            wb.diagnostics().map((d) => [d.code, d.path, d.element, d.attribute, d.rawValue]),
        ).toEqual([
            ['INVALID_VALUE', '/xl/worksheets/sheet1.xml', 'autoFilter', 'ref', '$A$1:$B$5'],
            ['INVALID_VALUE', '/xl/tables/table1.xml', 'autoFilter', 'ref', '$A$1:$B$5'],
            ['INVALID_VALUE', '/xl/pivotTables/pivotTable1.xml', 'autoFilter', 'ref', '$A$1:$B$5'],
        ]);
    });

    it('放行 xl/styles.xml 中的 6 位 hex rgb，保留原文、记录 INVALID_VALUE 并由 Facade 正确解析 6 位 RRGGBB', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/styles" Target="styles.xml"/>
            </Relationships>`,
            'xl/styles.xml': `<styleSheet xmlns="${SPREADSHEET_NS}">
                <fonts count="2">
                    <font><color rgb="000000"/></font>
                    <font><color indexed="0"/></font>
                </fonts>
                <fills count="1">
                    <fill><patternFill patternType="solid"><fgColor rgb=" c4c4c4 "/></patternFill></fill>
                </fills>
                <borders count="1"><border><left style="thin"><color rgb="FFFFFF"/></left></border></borders>
                <cellXfs count="2">
                    <xf fontId="0" fillId="0" borderId="0" applyFont="1" applyFill="1" applyBorder="1"/>
                    <xf fontId="1" fillId="0" borderId="0" applyFont="1"/>
                </cellXfs>
                <colors><indexedColors><rgbColor rgb="123456"/></indexedColors></colors>
            </styleSheet>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1" s="0"/><c r="B1" s="1"/></row></sheetData></worksheet>`,
        });

        const wb = openWorkbook(bytes);
        const styles = wb.parts.styles();
        expect(styles?.fonts[0]?.color?.rgb).toBe('000000');
        expect(styles?.fills[0]?.patternFill?.fgColor?.rgb).toBe('c4c4c4');
        expect(styles?.borders[0]?.left?.color?.rgb).toBe('FFFFFF');
        expect(styles?.colors?.indexedColors[0]?.rgb).toBe('123456');
        expect(
            styles?.diagnostics.map((d) => [d.code, d.element, d.attribute, d.rawValue]),
        ).toEqual([
            ['INVALID_VALUE', 'color', 'rgb', '000000'],
            ['INVALID_VALUE', 'fgColor', 'rgb', ' c4c4c4 '],
            ['INVALID_VALUE', 'color', 'rgb', 'FFFFFF'],
            ['INVALID_VALUE', 'rgbColor', 'rgb', '123456'],
        ]);

        // Facade resolves 6-digit RGB directly without stripping leading 2 chars
        const ws = wb.worksheetAt(0);
        const styleA1 = ws?.cell('A1')?.style();
        expect(styleA1?.font?.color?.rgb).toBe('000000');
        expect(styleA1?.fill?.fgColor?.rgb).toBe('C4C4C4');
        expect(styleA1?.border?.left?.color?.rgb).toBe('FFFFFF');
        expect(ws?.cell('B1')?.style()?.font?.color?.rgb).toBe('123456');
        expect(wb.diagnostics()).toEqual(styles?.diagnostics);
    });
});

describe('标准数据条颜色', () => {
    function dataBar(rgb: string) {
        return workbookWithSheetData(`<conditionalFormatting sqref="A1:A4">
            <cfRule type="dataBar" priority="1"><dataBar>
                <cfvo type="min"/><cfvo type="max"/><color rgb="${rgb}"/>
            </dataBar></cfRule>
        </conditionalFormatting>`);
    }

    it.each(['', '   ', 'FF638EC6'])('保留 rgb="%s"，仅空白值产生诊断', (rgb) => {
        const wb = dataBar(rgb);
        const sheet = wb.worksheetAt(0)?.parts.worksheet;
        expect(sheet?.conditionalFormattings[0]?.cfRules[0]?.dataBar?.color.rgb).toBe(rgb);
        expect(sheet?.diagnostics).toEqual(
            rgb.trim()
                ? []
                : [
                      {
                          code: 'INVALID_VALUE',
                          path: '/xl/worksheets/sheet1.xml',
                          element: 'color',
                          attribute: 'rgb',
                          rawValue: rgb,
                          message: `Empty rgb "${rgb}" on <color> in /xl/worksheets/sheet1.xml`,
                      },
                  ],
        );
        expect(wb.diagnostics()).toEqual(sheet?.diagnostics);
    });

    it.each(['12345', '123456', 'ZZZZZZ', 'GGGGGGGG'])('拒绝非空非法 rgb="%s"', (rgb) => {
        expect(() => dataBar(rgb).worksheetAt(0)?.parts.worksheet).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET' }),
        );
    });
});
