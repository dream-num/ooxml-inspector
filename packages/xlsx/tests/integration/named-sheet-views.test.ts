import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

const source = readFileSync(
    new URL('../fixtures/excel-native/worksheet/filter-and-sort.xlsx', import.meta.url),
);
const id = '{11111111-1111-4111-8111-111111111111}';

function withViews(body: string) {
    const files = unzipSync(source);
    const relPath = 'xl/worksheets/_rels/sheet1.xml.rels';
    const types = files['[Content_Types].xml'];
    const rels = files[relPath];
    if (!types || !rels) throw new Error('缺少样张的内容类型或关系');
    files['[Content_Types].xml'] = strToU8(
        strFromU8(types).replace(
            '</Types>',
            '<Override PartName="/xl/namedSheetViews/namedSheetView1.xml" ContentType="application/vnd.ms-excel.namedsheetviews+xml"/></Types>',
        ),
    );
    files[relPath] = strToU8(
        strFromU8(rels).replace(
            '</Relationships>',
            '<Relationship Id="view" Type="http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView" Target="../namedSheetViews/namedSheetView1.xml"/></Relationships>',
        ),
    );
    files['xl/namedSheetViews/namedSheetView1.xml'] = strToU8(
        `<namedSheetViews xmlns="http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews">${body}</namedSheetViews>`,
    );
    return openWorkbook(zipSync(files));
}

it('在原生筛选样张的副本添加独立命名视图，不替换工作表的筛选和排序', () => {
    const original = openWorkbook(source).worksheetAt(0)?.parts;
    expect(original?.namedSheetViews()).toBeUndefined();
    const wb = withViews(
        `<namedSheetView name="A" id="${id}"><nsvFilter filterId="{00000000-0001-0000-0000-000000000000}" ref="D1:E4" tableId="0"><columnFilter colId="1"/><sortRules><sortRule colId="0"><sortCondition ref="D2:D4" descending="1"/></sortRule></sortRules></nsvFilter></namedSheetView>`,
    );
    const parts = wb.worksheetAt(0)?.parts;
    expect(parts?.worksheet.autoFilter).toEqual(original?.worksheet.autoFilter);
    const p = parts?.namedSheetViews();
    expect(p?.path).toBe('/xl/namedSheetViews/namedSheetView1.xml');
    expect(p?.namedSheetViews[0]?.nsvFilters[0]).toMatchObject({
        ref: 'D1:E4',
        tableId: 0,
        columnFilters: [{ colId: 1, filters: [] }],
        sortRules: {
            rules: [
                { colId: 0, condition: { type: 'sortCondition', ref: 'D2:D4', descending: true } },
            ],
        },
    });
    expect(parts?.worksheet.autoFilter).toEqual(original?.worksheet.autoFilter);
});
it('命名视图结构错误只作用于该入口，失败后重新读取', () => {
    const ws = withViews('<namedSheetView name="bad"/>').worksheetAt(0);
    expect(ws?.parts.worksheet.autoFilter?.ref).toBe('D1:E4');
    const errors: unknown[] = [];
    for (let i = 0; i < 2; i++) {
        try {
            ws?.parts.namedSheetViews();
        } catch (error) {
            errors.push(error);
        }
    }
    expect(errors).toHaveLength(2);
    expect(errors[0]).not.toBe(errors[1]);
    expect(errors[0]).toMatchObject({
        code: 'INVALID_NAMED_SHEET_VIEWS',
        path: '/xl/namedSheetViews/namedSheetView1.xml',
    });
});
