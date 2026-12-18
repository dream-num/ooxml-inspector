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
        expect(tables[0]?.dataFields?.fields[0]).toMatchObject({
            fld: 2,
            subtotal: undefined,
            baseField: 0,
            baseItem: 0,
        });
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
                pageFields: { count: 1, fields: [{ fld: 1, item: 1, hier: -1 }] },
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
    it('区分行列字段索引、字段成员和汇总方式', () => {
        const ws = sales('worksheet/pivot-table-column');
        const [pt] = ws.parts.pivotTables();
        expect(pt).toMatchObject({
            dataCaption: '值',
            applyNumberFormats: false,
            applyWidthHeightFormats: true,
            location: { ref: 'A9:D14', firstHeaderRow: 1, firstDataRow: 2, firstDataCol: 1 },
            pivotFields: {
                count: 3,
                fields: [
                    {
                        axis: 'axisRow',
                        showAll: false,
                        items: {
                            count: 4,
                            items: [{ x: 0 }, { x: 2 }, { x: 1 }, { t: 'default' }],
                        },
                    },
                    { axis: 'axisCol', items: { items: [{ x: 1 }, { x: 0 }, { t: 'default' }] } },
                    { dataField: true, axis: undefined },
                ],
            },
            rowFields: { fields: [{ x: 0 }] },
            colFields: { fields: [{ x: 1 }] },
            colItems: { items: [{ x: [{ v: undefined }] }, { x: [{ v: 1 }] }, { t: 'grand' }] },
            dataFields: { fields: [{ subtotal: 'average', fld: 2 }] },
            pivotTableStyleInfo: {
                name: 'PivotStyleLight16',
                showRowHeaders: true,
                showRowStripes: false,
            },
        });
        expect(pt?.extLst[0]?.type).toBe('unknown');
        expect(ws.cell('D14').value).toBe(6.5);
    });
    it('保留列轴的 -2、重复值字段和百分比显示方式', () => {
        const ws = sales('worksheet/pivot-table-percent');
        expect(ws.parts.pivotTables()[0]).toMatchObject({
            dataOnRows: undefined,
            colFields: { fields: [{ x: -2 }] },
            dataFields: {
                count: 2,
                fields: [
                    { fld: 2, showDataAs: undefined },
                    { fld: 2, showDataAs: 'percentOfTotal', numFmtId: 10 },
                ],
            },
            colItems: { items: [{ i: undefined }, { i: 1, x: [{ v: 1 }] }] },
        });
        expect(ws.cell('C10').value).toBeCloseTo(10 / 26);
    });
    it('移动值字段到行时保留行项目的重复数、值字段位置与省略的索引', () => {
        const [pt] = sales('worksheet/pivot-table-onrows').parts.pivotTables();
        expect(pt?.dataOnRows).toBe(true);
        expect(pt?.rowFields?.fields).toEqual([{ x: 0 }, { x: -2 }]);
        expect(pt?.rowItems?.items.slice(0, 3)).toEqual([
            { t: undefined, r: undefined, i: undefined, x: [{ v: undefined }] },
            { t: undefined, r: 1, i: undefined, x: [{ v: undefined }] },
            { t: undefined, r: 1, i: 1, x: [{ v: 1 }] },
        ]);
        expect(pt?.colItems?.items[0]?.x).toEqual([]);
    });
});
