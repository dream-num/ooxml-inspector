import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

function sample(name: string) {
    const file = new URL(`../fixtures/${name}.xlsx`, import.meta.url);
    const wb = openWorkbook(readFileSync(file));
    const cache = wb.parts.pivotCacheDefinitions()[0];
    if (!cache) throw new Error('missing pivot cache');
    return { cache, fields: cache.cacheFields.fields, sheet: wb.worksheet('Sales') };
}

it('地区的分组映射保留共享项顺序，包括重复索引', () => {
    const { fields, sheet } = sample('excel-native/workbook/pivot-groups-discrete');
    expect(fields[0]?.sharedItems?.items).toMatchObject([
        { v: 'East' },
        { v: 'West' },
        { v: 'North' },
    ]);
    expect(fields[0]?.fieldGroup).toMatchObject({ par: 3, base: undefined });
    expect(fields[3]?.fieldGroup).toMatchObject({
        base: 0,
        discretePr: { count: 3, x: [{ v: 1 }, { v: 0 }, { v: 1 }] },
        groupItems: {
            count: 2,
            items: [
                { type: 's', v: 'West' },
                { type: 's', v: '数据组1' },
            ],
        },
    });
    expect(sheet?.cell('B10').value).toBe(14);
});
it('区分缓存刷新特性与打开时刷新开关', () => {
    const before = sample('excel-resaved/workbook/pivot-groups-calendar').cache;
    expect(before.refreshOnLoad).toBe(true);
    expect(before.extLst.map((e) => e.type)).toEqual(['pivotCacheDefinition', 'dataSourceClean']);
    const after = sample('excel-resaved/workbook/pivot-group-interval').cache;
    expect(after.refreshOnLoad).toBeUndefined();
    expect(after.extLst).toMatchObject([
        { type: 'pivotCacheDefinition' },
        {
            type: 'cacheVersionInfo',
            uri: '{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}',
            requiredFeature: [],
            lastRefreshFeature: ['Autorefresh'],
        },
        { type: 'dataSourceClean', value: true },
    ]);
});

it('读取 Excel 重存的月份分组步长 32768', () => {
    const { fields } = sample('excel-resaved/workbook/pivot-group-interval');
    expect(fields[3]?.fieldGroup?.rangePr).toMatchObject({
        groupBy: 'months',
        groupInterval: 32768,
    });
});

it('日期的年、月分组分别保留范围边界和标签', () => {
    const { fields, sheet } = sample('excel-resaved/workbook/pivot-groups-calendar');
    expect(fields[0]?.fieldGroup).toMatchObject({ par: 4, rangePr: undefined });
    const month = fields[3]?.fieldGroup;
    expect(month).toMatchObject({
        base: 0,
        rangePr: {
            groupBy: 'months',
            startDate: '2023-03-17T00:00:00',
            endDate: '2023-03-21T00:00:00',
            groupInterval: undefined,
            autoStart: undefined,
        },
    });
    expect(month?.groupItems?.items).toHaveLength(14);
    expect(month?.groupItems?.items[3]).toMatchObject({ v: '3月' });
    expect(fields[4]?.fieldGroup).toMatchObject({
        base: 0,
        rangePr: { groupBy: 'years' },
        groupItems: { count: 3 },
    });
    expect(sheet?.cell('B12').value).toBe(26);
});
it('数值分组保留省略的 groupBy、显式零与两侧边界标签', () => {
    const { fields, sheet } = sample('excel-resaved/workbook/pivot-groups-numeric');
    expect(fields[0]?.fieldGroup).toMatchObject({
        base: 0,
        rangePr: {
            groupBy: undefined,
            autoStart: false,
            autoEnd: false,
            startNum: 0,
            endNum: 15,
            groupInterval: 5,
        },
        groupItems: {
            count: 5,
            items: [{ v: '<0' }, { v: '0-4' }, { v: '5-9' }, { v: '10-15' }, { v: '>15' }],
        },
    });
    expect(sheet?.cell('B11').value).toBe(15);
});
