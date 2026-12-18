import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

describe('Excel 刷新透视表高级筛选', () => {
    function filtered(name: string) {
        const file = new URL(
            `../fixtures/excel-resaved/worksheet/pivot-filters-${name}.xlsx`,
            import.meta.url,
        );
        const sheet = openWorkbook(readFileSync(file)).worksheetAt(0);
        return { sheet, filters: sheet?.parts.pivotTables()[0]?.filters };
    }
    it('值筛选和列标签筛选共存，内外两层 filters 分开读取', () => {
        const { sheet, filters } = filtered('pair');
        expect(filters).toMatchObject({
            count: 2,
            filters: [
                {
                    id: 1,
                    fld: 0,
                    type: 'valueGreaterThan',
                    iMeasureFld: 0,
                    evalOrder: undefined,
                    autoFilter: {
                        ref: 'A1',
                        filterColumns: [
                            {
                                colId: 0,
                                customFilters: {
                                    customFilters: [{ operator: 'greaterThan', val: '5' }],
                                },
                            },
                        ],
                    },
                },
                {
                    id: 2,
                    fld: 1,
                    type: 'captionEqual',
                    stringValue1: 'Coffee',
                    iMeasureFld: undefined,
                    autoFilter: { filterColumns: [{ filters: { filters: [{ val: 'Coffee' }] } }] },
                },
            ],
        });
        expect(sheet?.cell('A11').value).toBe('West');
        expect(sheet?.cell('C12').value).toBe(12);
    });
    it('保留双边标签和自动筛选中的运算符', () => {
        const { filters, sheet } = filtered('between');
        expect(filters?.filters[0]).toMatchObject({
            type: 'captionBetween',
            stringValue1: 'E',
            stringValue2: 'P',
            autoFilter: {
                filterColumns: [
                    {
                        customFilters: {
                            and: true,
                            customFilters: [
                                { operator: 'greaterThanOrEqual', val: 'E' },
                                { operator: 'lessThanOrEqual', val: 'P' },
                            ],
                        },
                    },
                ],
            },
        });
        expect(sheet?.cell('D13').value).toBeCloseTo(14 / 3);
    });
    it('按前两项筛选时保留 Excel 写回的 filterVal', () => {
        const { filters, sheet } = filtered('rank');
        expect(filters?.filters[0]).toMatchObject({
            type: 'count',
            autoFilter: {
                filterColumns: [
                    { top10: { val: 2, filterVal: 2, top: undefined, percent: undefined } },
                ],
            },
        });
        expect(sheet?.cell('D13').value).toBeCloseTo(22 / 3);
    });

    it('保留整日开关与原始日期上界，样张结果包含结束日中午的数据', () => {
        const file = new URL(
            '../fixtures/excel-native/worksheet/pivot-filters-whole-day.xlsx',
            import.meta.url,
        );
        const sheet = openWorkbook(readFileSync(file)).worksheetAt(0);
        const rule = sheet?.parts.pivotTables()[0]?.filters?.filters[0];
        expect(rule?.type).toBe('dateBetween');
        expect(rule?.extLst).toStrictEqual([
            {
                type: 'pivotFilter',
                uri: '{0605FD5F-26C8-4aeb-8148-2DB25E43C511}',
                useWholeDay: true,
            },
        ]);
        expect(rule?.autoFilter.filterColumns[0]?.customFilters).toEqual({
            and: true,
            customFilters: [
                { operator: 'greaterThanOrEqual', val: '45003' },
                { operator: 'lessThanOrEqual', val: '45004' },
            ],
        });
        expect(sheet?.cell('A11').value).toBe(45004.5);
        expect(sheet?.cell('B12').value).toBe(15);
    });
});
