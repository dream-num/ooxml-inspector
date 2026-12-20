import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

const original = readFileSync(
    new URL('../fixtures/excel-native/workbook/slicers-pivot.xlsx', import.meta.url),
);
const path = 'xl/slicerCaches/slicerCache1.xml';
function modified(id: string) {
    const files = unzipSync(original);
    const cache = files[path];
    if (!cache) throw new Error('Missing first slicer cache');
    const data = `<data><olap pivotCacheId="${id}"><levels count="2"><level uniqueName="[All]" count="1"/>
        <level uniqueName="[Year]" count="4"><ranges><range startItem="0"><i n="[Year].&amp;[2018]" c="2018"/><i n="[Year].&amp;[2019]" c="2019"/></range></ranges></level></levels>
        <selections count="1"><selection n="[All]"/></selections></olap></data>
        <extLst><x:ext uri="{470722E0-AACD-4C17-9CDC-17EF765DBC7E}" xmlns:b="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">
        <b:slicerCacheHideItemsWithNoData count="1"><b:slicerCacheOlapLevelName uniqueName="[Year]" count="0"/></b:slicerCacheHideItemsWithNoData>
        </x:ext></extLst>`;
    files[path] = strToU8(strFromU8(cache).replace(/<data>[\s\S]*?<\/data>/, data));
    return openWorkbook(zipSync(files));
}

it('工作簿副本的 OLAP 与普通透视表切片器独立保留，层级总数可以超过已缓存项数', () => {
    const wb = modified('4294967295');
    const parts = wb.parts.slicerCaches();
    expect(wb.parts.slicerCaches()).toBe(parts);
    const data = parts[0]?.data;
    if (data?.type !== 'olap') expect.fail('缺少 OLAP 切片器');
    expect(data.pivotCacheId).toBe(4294967295);
    const level = data.levels?.items[1];
    expect(level?.count).toBe(4);
    expect(level?.ranges?.[0]?.i.map((i) => i.n)).toEqual(['[Year].&[2018]', '[Year].&[2019]']);
    expect(data.selections?.items).toEqual([{ n: '[All]', p: [] }]);
    expect(parts[0]?.extLst[0]).toMatchObject({
        type: 'slicerCacheHideItemsWithNoData',
        count: 1,
        items: [{ uniqueName: '[Year]', count: 0 }],
    });
    expect(parts[1]?.data?.type).toBe('tabular');
});
it('缓存结构错误不阻止访问独立的工作表切片器视图', () => {
    const wb = modified('bad');
    const sheet = wb.worksheet('Sales');
    expect(sheet?.parts.slicers()[0]?.slicers).toHaveLength(2);
    expect(() => wb.parts.slicerCaches()).toThrowError(
        expect.objectContaining({ code: 'INVALID_SLICER_CACHE', path: `/${path}` }),
    );
    expect(sheet?.parts.slicers()[0]?.slicers).toHaveLength(2);
});
