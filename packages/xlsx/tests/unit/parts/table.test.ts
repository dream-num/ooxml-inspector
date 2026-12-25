import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { XlsxError } from '../../../src/errors.js';
import { openWorkbook } from '../../../src/index.js';
import { parseTablePart } from '../../../src/parts/table/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function makeTablePart(xml: string) {
    const archive = zipSync({
        '[Content_Types].xml': strToU8(
            `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        ),
        'xl/tables/table1.xml': strToU8(xml),
    });
    const part = openPackage(archive).part('/xl/tables/table1.xml');
    if (part === undefined) {
        throw new Error('missing table part');
    }
    return part;
}

function expectTableError(xml: string, code: string): void {
    try {
        parseTablePart(makeTablePart(xml));
        expect.unreachable(`expected ${code} for ${xml}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}

describe('表格、自动筛选与表列的标识', () => {
    const xr = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
    const xr3 = 'http://schemas.microsoft.com/office/spreadsheetml/2016/revision3';
    const uid = '{ABCDEF01-2345-6789-ABCD-0123456789AB}';

    function table(attrs: string, filter: string, column: string): string {
        return `<table xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${xr}" xmlns:c="${xr3}"
                   id="1" displayName="Orders" ref="A1:A2" ${attrs}>
            <autoFilter ${filter}/>
            <tableColumns><tableColumn id="1" name="Item" ${column}/></tableColumns>
        </table>`;
    }

    it('仅表列使用 revision3，忽略同名的其他属性', () => {
        const part = parseTablePart(
            makeTablePart(
                table('c:uid="other"', `r:uid="${uid}"`, `r:uid="other" c:uid=" ${uid}&#xD;"`),
            ),
        );
        expect(part.uid).toBeUndefined();
        expect(part.autoFilter?.uid).toBe(uid);
        expect(part.tableColumns[0]?.uid).toBe(uid);
    });

    it('表格 uid 不替代省略的筛选和表列 uid', () => {
        const part = parseTablePart(
            makeTablePart(table(`r:uid="${uid}"`, 'uid="other"', 'r:uid="other"')),
        );
        expect(part.uid).toBe(uid);
        expect(part.autoFilter).toHaveProperty('uid', undefined);
        expect(part.tableColumns[0]).toHaveProperty('uid', undefined);
    });

    it.each([
        ['r:uid=""', '', ''],
        ['', 'r:uid="bad"', ''],
        ['', '', `c:uid="${uid.toLowerCase()}"`],
    ])('非法标识按表格错误上报 %s %s %s', (attrs, filter, column) => {
        expectTableError(table(attrs, filter, column), 'INVALID_TABLE');
    });
});

describe('parts/table (parseTablePart & FWorksheet.tableParts)', () => {
    it('faithfully parses <table> with autoFilter, sortState, tableColumns formulas, tableStyleInfo, and xmlDocument()', () => {
        const part = makeTablePart(
            `<table xmlns="${SPREADSHEET_STRICT_NS}" id="1" name="Sales_x0020_Tbl" displayName="SalesTbl" comment="Note" ref="a1:c5" tableType="worksheet" headerRowCount="1" totalsRowCount="1" totalsRowShown="1" headerRowDxfId="0" dataDxfId="1" totalsRowDxfId="2">
                <autoFilter ref="A1:C4"/>
                <sortState ref="A2:C4"><sortCondition ref="B2:B4" descending="1"/></sortState>
                <tableColumns count="3">
                    <tableColumn id="1" name="Item" totalsRowLabel="Total"/>
                    <tableColumn id="2" name="Qty" totalsRowFunction="sum"/>
                    <tableColumn id="3" name="Total" totalsRowFunction="custom">
                        <calculatedColumnFormula array="0">[Qty]*10</calculatedColumnFormula>
                        <totalsRowFormula>SUBTOTAL(109,[Total])</totalsRowFormula>
                        <xmlColumnPr mapId="1" xpath="/root/total" denormalized="1" xmlDataType="double"/>
                    </tableColumn>
                </tableColumns>
                <tableStyleInfo name="TableStyleMedium9" showFirstColumn="0" showLastColumn="1" showRowStripes="1" showColumnStripes="0"/>
            </table>`,
        );

        const tbl = parseTablePart(part);
        expect(tbl.path).toBe('/xl/tables/table1.xml');
        expect(tbl.rawPart).toBe(part);
        expect(tbl.id).toBe(1);
        expect(tbl.name).toBe('Sales Tbl');
        expect(tbl.displayName).toBe('SalesTbl');
        expect(tbl.comment).toBe('Note');
        expect(tbl.ref).toBe('a1:c5');
        expect(tbl.tableType).toBe('worksheet');
        expect(tbl.totalsRowCount).toBe(1);
        expect(tbl.autoFilter?.ref).toBe('A1:C4');
        expect(tbl.sortState?.ref).toBe('A2:C4');
        expect(tbl.tableColumns).toHaveLength(3);
        expect(tbl.tableColumns[2]).toMatchObject({
            id: 3,
            name: 'Total',
            totalsRowFunction: 'custom',
            calculatedColumnFormula: { array: false, text: '[Qty]*10' },
            totalsRowFormula: { array: undefined, text: 'SUBTOTAL(109,[Total])' },
            xmlColumnPr: {
                mapId: 1,
                xpath: '/root/total',
                denormalized: true,
                xmlDataType: 'double',
            },
        });
        expect(tbl.tableStyleInfo).toEqual({
            name: 'TableStyleMedium9',
            showFirstColumn: false,
            showLastColumn: true,
            showRowStripes: true,
            showColumnStripes: false,
        });
        const raw = tbl.xmlDocument();
        expect(raw.root.name).toBe('table');
        expect(tbl.xmlDocument()).toBe(raw);
    });

    it('rejects malformed <table> XML and missing Sheet table targets', () => {
        expectTableError(`<notTable xmlns="${SPREADSHEET_NS}"/>`, 'INVALID_TABLE');
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" displayName="T" ref="A1:B2"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="bad"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`,
            'INVALID_CELL_REF',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="A1:B2"/>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="A1:B2"><tableColumns/></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="A1:B2"><tableStyleInfo/><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="0" displayName="T" ref="A1:B2"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="Bad Name" ref="A1:B2"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="Bad_x0020_Name" ref="A1:B2"><tableColumns><tableColumn id="1" name="A"/></tableColumns></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="A1:B2"><tableColumns><tableColumn id="1" name="A"/><tableColumn id="1" name="B"/></tableColumns></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="A1:B2"><tableColumns><tableColumn id="1" name="A"/><tableColumn id="2" name="A"/></tableColumns></table>`,
            'INVALID_TABLE',
        );
        expectTableError(
            `<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="A1:B2"><tableColumns><tableColumn id="1" name="A"><xmlColumnPr mapId="1"/></tableColumn></tableColumns></table>`,
            'INVALID_TABLE',
        );

        const missingTableZip = zipSync({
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
                `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetData/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`,
            ),
            'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
                `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/missing.xml"/></Relationships>`,
            ),
        });
        const wb = openWorkbook(missingTableZip);
        try {
            wb.worksheet('S1')?.parts.tables();
            expect.unreachable('expected INVALID_TABLE');
        } catch (err) {
            expect(err).toBeInstanceOf(XlsxError);
            expect((err as XlsxError).code).toBe('INVALID_TABLE');
        }
    });
});

describe('表格的筛选和排序扩展', () => {
    const table = (
        body: string,
    ) => `<table xmlns="${SPREADSHEET_STRICT_NS}" id="1" displayName="T" ref="A1:A3">
        ${body}<tableColumns><tableColumn id="1" name="Name"/></tableColumns>
    </table>`;

    it('表格收集筛选内和直属排序区域的诊断', () => {
        const part = parseTablePart(
            makeTablePart(
                table('<autoFilter><sortState ref="A:C"/></autoFilter><sortState ref="2:3"/>'),
            ),
        );
        expect(part.diagnostics).toMatchObject([
            { path: part.path, code: 'INVALID_VALUE', element: 'sortState', rawValue: 'A:C' },
            { path: part.path, code: 'INVALID_VALUE', element: 'sortState', rawValue: '2:3' },
        ]);
    });

    it('表格、筛选、筛选列和排序分别保留各自的扩展', () => {
        const part = parseTablePart(
            makeTablePart(
                table(`<autoFilter ref="A1:A3">
            <filterColumn colId="0"><extLst><ext uri="col"/></extLst></filterColumn>
            <extLst><ext uri="filter"/></extLst></autoFilter>
            <sortState ref="A2:A3"><extLst><ext uri="sort"/></extLst></sortState>`),
            ),
        );
        expect(part.autoFilter?.filterColumns[0]?.extLst[0]?.uri).toBe('col');
        expect(part.autoFilter?.extLst[0]?.uri).toBe('filter');
        expect(part.sortState?.extLst[0]?.uri).toBe('sort');
        expect(part.extLst).toEqual([]);
    });

    it.each([
        '<autoFilter><extLst/><extLst/></autoFilter>',
        '<autoFilter><filterColumn colId="0"><extLst><bad/></extLst></filterColumn></autoFilter>',
        '<sortState ref="A2:A3"><extLst/><sortCondition ref="A2:A3"/></sortState>',
    ])('沿用表格错误码 %s', (body) => {
        expectTableError(table(body), 'INVALID_TABLE');
    });
});

it.each([
    '<m:Choice Requires="x"><x:customFilters and="bad"><x:customFilter/></x:customFilters></m:Choice>',
    '<m:Choice Requires="x"><filters><x:filter/></filters></m:Choice><m:Fallback><filters><filter val="Beta"><x:filter/></filter></filters></m:Fallback>',
])('表格内的长文本筛选错误保留表格路径和错误码 %#', (branches) => {
    const part = makeTablePart(`<table xmlns="${SPREADSHEET_NS}" id="1" displayName="T" ref="A1:A3"
        xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
        <autoFilter><filterColumn colId="0"><m:AlternateContent>
          ${branches}
        </m:AlternateContent></filterColumn></autoFilter>
        <tableColumns><tableColumn id="1" name="Name"/></tableColumns></table>`);
    expect(() => parseTablePart(part)).toThrowError(
        expect.objectContaining({ code: 'INVALID_TABLE', path: '/xl/tables/table1.xml' }),
    );
});
