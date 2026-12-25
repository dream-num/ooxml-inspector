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

it('Excel 重存的 A1、B2 共享红图，C3 独立引用蓝图，按关系 ID 定位 PNG', () => {
    const bytes = readFileSync(
        new URL('../fixtures/excel-resaved/worksheet/local-images.xlsx', import.meta.url),
    );
    const files = unzipSync(bytes);
    const wb = openWorkbook(bytes);
    const ws = wb.worksheet('Sheet1');
    if (!ws) throw new Error('缺少 Sheet1');
    expect(ws.pictures()).toHaveLength(0);
    for (const [ref, index, text] of [
        ['A1', 0, 'Red square'],
        ['B2', 0, 'Red square'],
        ['C3', 1, 'Blue square'],
    ] as const) {
        const cell = ws.cell(ref);
        const rv = cell.richValue();
        expect(rv?.typeName).toBe('_localImage');
        expect(rv?.index).toBe(index);
        expect(rv?.fallback).toBeUndefined();
        expect(rv?.property('_rvRel:LocalImageIdentifier')?.rawValue).toBe(String(index));
        expect(rv?.property('CalcOrigin')).toEqual({
            name: 'CalcOrigin',
            keyType: 'i',
            rawValue: '5',
        });
        expect(rv?.property('Text')).toEqual({ name: 'Text', keyType: 's', rawValue: text });
        const image = rv?.imagePart();
        const path = `xl/media/image${index + 1}.png`;
        expect(image?.path).toBe(`/${path}`);
        expect(image?.bytes()).toEqual(files[path]);
        expect(cell.valueType).toBe('error');
        expect(cell.value).toBe('#VALUE!');
    }
    const red = ws.cell('A1').richValue();
    const blue = ws.cell('C3').richValue();
    expect(ws.cell('B2').richValue()).toBe(red);
    expect(ws.cell('B2').richValue()?.imagePart()).toBe(red?.imagePart());
    expect(blue?.imagePart()).not.toBe(red?.imagePart());
    expect(blue?.structurePartModel).toBe(red?.structurePartModel);
    expect(ws.cell('B1').richValue()).toBeUndefined();
    expect(ws.cell('C1').richValue()).toBeUndefined();
});

it('Excel 原生 Empty!H1 分别通过 cm 和 vm 读取动态数组与非图片错误富值', () => {
    const wb = openWorkbook(readFileSync(file));
    const cell = wb.worksheet('Empty')?.cell('H1');
    const rv = cell?.richValue();
    expect(rv?.typeName).toBe('_error');
    expect(rv?.property('errorType')?.rawValue).toBe('8');
    expect(rv?.imagePart()).toBeUndefined();
    expect(cell?.formula()?.isDynamic).toBe(true);
});
