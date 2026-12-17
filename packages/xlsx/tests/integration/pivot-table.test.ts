import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

function sales(name: string) {
    const path = new URL(`../fixtures/excel-native/${name}.xlsx`, import.meta.url);
    const ws = openWorkbook(readFileSync(path)).worksheet('Sales');
    if (!ws) throw new Error(name);
    return ws;
}

describe('Excel 透视表定义', () => {
    it('按工作表关系顺序列出三张透视表，保留共享缓存的两张定义', () => {
        const ws = sales('workbook/pivot-cache-references');
        const tables = ws.parts.pivotTables();
        expect(tables.map(({ name, cacheId, location }) => [name, cacheId, location.ref])).toEqual([
            ['数据透视表1', 0, 'A9:B13'],
            ['数据透视表2', 0, 'E9:F13'],
            ['数据透视表3', 4, 'I9:J12'],
        ]);
        expect(tables[0]?.location.rowPageCount).toBeUndefined();
        expect(tables[0]?.location.colPageCount).toBeUndefined();
    });
    it('报表筛选项位于 B7，透视表声明的区域从 A9 开始', () => {
        const ws = sales('worksheet/pivot-table-page');
        expect(ws.cell('B7').value).toBe('Tea');
        expect(ws.parts.pivotTables()).toMatchObject([
            {
                name: '数据透视表1',
                cacheId: 39,
                dataCaption: '值',
                location: {
                    ref: 'A9:B11',
                    firstHeaderRow: 1,
                    firstDataRow: 1,
                    firstDataCol: 1,
                    rowPageCount: 1,
                    colPageCount: 1,
                },
            },
        ]);
    });
});

it('分别读取值行、替代文字与布局默认值，保留原生文件的空布局声明', () => {
    const original = sales('worksheet/pivot-table-page').parts.pivotTables()[0];
    expect(original?.extLst).toMatchObject([
        {
            type: 'pivotTableDefinition',
            hideValuesRow: true,
            altText: undefined,
            fillDownLabelsDefault: undefined,
        },
        {
            type: 'pivotTableDefinition16',
            EnabledSubtotalsDefault: undefined,
            SubtotalsOnTopDefault: undefined,
            InsertBlankRowDefault: undefined,
        },
    ]);
    const file = new URL('../fixtures/excel-resaved/worksheet/pivot-layout.xlsx', import.meta.url);
    const pt = openWorkbook(readFileSync(file)).worksheet('Sales')?.parts.pivotTables()[0];
    expect(pt?.extLst).toMatchObject([
        {
            type: 'pivotTableDefinition',
            hideValuesRow: true,
            fillDownLabelsDefault: true,
            altText: 'Sales & Tea',
            altTextSummary: 'Regional sales',
        },
        {
            type: 'pivotTableDefinition16',
            EnabledSubtotalsDefault: undefined,
            SubtotalsOnTopDefault: false,
            InsertBlankRowDefault: true,
        },
    ]);
});
