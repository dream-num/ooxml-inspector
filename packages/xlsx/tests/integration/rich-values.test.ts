import { readFileSync } from 'node:fs';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

const file = new URL(
    '../fixtures/excel-native/worksheet/arrays-and-data-tables.xlsx',
    import.meta.url,
);

it('独立核对 Excel 原生错误值、结构和全局标志，缺少图片关系表时返回 undefined', () => {
    const wb = openWorkbook(readFileSync(file));
    const parts = wb.parts;
    const d = parts.richValueData();
    expect(d?.path).toBe('/xl/richData/rdrichvalue.xml');
    expect(d?.rv).toStrictEqual([{ s: 0, fb: undefined, v: ['0', '8', '2', '1'] }]);
    expect(parts.richValueStructure()?.s).toEqual([
        {
            t: '_error',
            k: ['colOffset', 'errorType', 'rwOffset', 'subType'].map((n) => ({ n, t: 'i' })),
        },
    ]);
    const info = parts.richValueTypes();
    expect(info?.global?.keyFlags).toHaveLength(10);
    expect(info?.global?.keyFlags[0]?.flag[0]).toEqual({ name: 'ExcludeFromFile', value: true });
    expect(info?.types).toBeUndefined();
    expect(parts.richValueRels()).toBeUndefined();
    expect(wb.diagnostics()).toEqual([]);
});

it('富值正文损坏不影响打开和元数据访问', () => {
    const files = unzipSync(readFileSync(file));
    files['xl/richData/rdrichvalue.xml'] = strToU8('<wrong/>');
    const parts = openWorkbook(zipSync(files)).parts;
    expect(parts.metadata()?.path).toBe('/xl/metadata.xml');
    expect(() => parts.richValueData()).toThrowError(
        expect.objectContaining({
            code: 'INVALID_RICH_VALUE_DATA',
            path: '/xl/richData/rdrichvalue.xml',
        }),
    );
});
