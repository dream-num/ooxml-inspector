import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

const base = readFileSync(
    new URL('../fixtures/excel-native/workbook/pivot-groups-discrete.xlsx', import.meta.url),
);
const path = 'xl/pivotCache/pivotCacheDefinition1.xml';
function modified(body: string) {
    const files = unzipSync(base);
    const xml = files[path];
    if (!xml) throw new Error('missing pivot cache definition');
    files[path] = strToU8(strFromU8(xml).replace('</cacheFields>', `</cacheFields>${body}`));
    return openWorkbook(zipSync(files));
}

it('在缓存定义副本内保留 OLAP 取值、层次索引和命名集，单取与批取复用', () => {
    const wb =
        modified(`<tupleCache><entries count="40"><n v="1642327.6862000017" in="0"><tpls c="2"><tpl fld="2" item="0"/><tpl fld="1" item="0"/></tpls></n></entries>
    <queryCache><query mdx="[Product]"><tpls><tpl hier="104" item="4294967295"/></tpls></query></queryCache>
    <serverFormats count="1"><serverFormat culture="en-US"/></serverFormats></tupleCache>
    <calculatedMembers count="2"><calculatedMember name="[M]" mdx="1" memberName="M" hierarchy="[Measures]"/><calculatedMember name="[TestSet]" mdx="[Product].Children" solveOrder="2" set="1"/></calculatedMembers>`);
    const p = wb.parts.pivotCacheDefinition(296);
    expect(p).toBe(wb.parts.pivotCacheDefinitions()[0]);
    expect(p?.tupleCache).toBeUndefined();
    expect(p?.tupleCacheData?.entries).toMatchObject({
        count: 40,
        items: [
            {
                v: 1642327.6862000017,
                in: 0,
                tpls: [
                    {
                        c: 2,
                        tpl: [
                            { fld: 2, item: 0 },
                            { fld: 1, item: 0 },
                        ],
                    },
                ],
            },
        ],
    });
    expect(p?.tupleCacheData?.queryCache?.items[0]?.tpls?.tpl[0]?.item).toBe(4294967295);
    expect(p?.tupleCacheData?.serverFormats?.items[0]?.culture).toBe('en-US');
    expect(p?.calculatedMembers?.items).toMatchObject([
        { set: undefined, memberName: 'M' },
        { set: true, name: '[TestSet]', solveOrder: 2 },
    ]);
    expect(p?.extLst.length).toBeGreaterThan(0);
});

it('打开和读取工作表不依赖缓存，访问定义及其记录时报告同一结构错误', () => {
    const wb = modified('<tupleCache><entries/></tupleCache>');
    expect(wb.worksheet('Sales')).toBeDefined();
    for (const access of [
        () => wb.parts.pivotCacheDefinition(296),
        () => wb.parts.pivotCacheDefinitions(),
        () => wb.parts.pivotCacheRecords(296),
    ]) {
        expect(access).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION', path: `/${path}` }),
        );
    }
});
