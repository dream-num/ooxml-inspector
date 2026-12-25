import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

function sheet(name: string) {
    const file = new URL(`../fixtures/${name}.xlsx`, import.meta.url);
    const ws = openWorkbook(readFileSync(file)).worksheet('Axes');
    if (!ws) throw new Error(name);
    return ws;
}

describe('坐标样式选择', () => {
    it.each([
        ['synthetic/styles/adjacent-columns', [1, 1, 2, 2]],
        ['synthetic/styles/overlapping-columns', [1, 2, 2, 2]],
        ['excel-resaved/styles/overlapping-columns', [1, 2, 2, 2]],
        ['synthetic/styles/overlapping-columns-reversed', [1, 1, 1, 2]],
        ['synthetic/styles/nested-columns', [1, 4, 1, 0]],
        ['synthetic/styles/identical-column-ranges', [2, 2, 2, 0]],
        ['synthetic/styles/column-overlap-omitted-style', [1, 0, 1, 0]],
        ['synthetic/styles/column-overlap-zero-style', [1, 0, 1, 0]],
    ] as const)('%s 按最后一条覆盖记录选列样式', (name, expected) => {
        const ws = sheet(name);
        expect(['B1', 'C1', 'D1', 'E1'].map((ref) => ws.cell(ref).style()?.index)).toEqual(
            expected,
        );
        expect(ws.cell('C2').style()?.index).toBe(0);
        expect(ws.cell('C3').style()?.numFmt.id).toBe(9);
    });

    it('交叠列按最后一条覆盖记录解析，省略 style 时 declaredStyle 返回 undefined 且坐标样式回退 XF 0', () => {
        const ws = sheet('synthetic/styles/column-overlap-omitted-style');
        expect(ws.col('B').declaredStyle()?.index).toBe(1);
        expect(ws.col('C').declaredStyle()).toBeUndefined();
        expect(ws.col('D').declaredStyle()?.index).toBe(1);
        expect(ws.cell('C1').style()?.index).toBe(0);

        const reversed = sheet('synthetic/styles/overlapping-columns-reversed');
        expect(reversed.col('B').declaredStyle()?.index).toBe(1);
        expect(reversed.col('C').declaredStyle()?.index).toBe(1);
        expect(reversed.col('D').declaredStyle()?.index).toBe(1);
        expect(reversed.col('E').declaredStyle()?.index).toBe(2);
    });

    it.each([
        'synthetic/styles/merged-cell-coordinates',
        'synthetic/styles/unmerged-cell-coordinates',
        'excel-resaved/styles/merged-cell-coordinates',
    ])('%s 逐坐标取格式，不复制左上角', (name) => {
        const ws = sheet(name);
        expect(['A2', 'B2', 'C2', 'D2'].map((ref) => ws.cell(ref).style()?.numFmt.id)).toEqual([
            176, 9, 0, 2,
        ]);
    });

    it('Excel 写入合并区域各坐标的独立格式优先', () => {
        const ws = sheet('excel-native/styles/merged-cell-formats');
        expect(ws.cell('D3').style()?.numFmt.formatCode).toBe('0.0000');
        expect(ws.cell('E6').style()?.numFmt.id).toBe(2);
    });

    it('隐藏的稀疏行列仍区分缺失、空记录及显式格式', () => {
        const ws = sheet('synthetic/styles/hidden-sparse-cells');
        expect(
            ['Z1000', 'AA1000', 'AB1000', 'Z1001'].map((ref) => ws.cell(ref).style()?.index),
        ).toEqual([2, 0, 4, 1]);
    });

    it('文本、布尔值与公式记录省略 s 时都选 XF 0', () => {
        const ws = sheet('synthetic/styles/cell-value-types');
        for (const cell of ws.range('A1:D4').iterCells())
            expect(cell.style()?.index, cell.ref).toBe(0);
    });

    it.each(['missing-styles-part', 'missing-cell-xfs'])('%s 缺少默认 XF 时不构造记录', (name) => {
        const original = sheet(`synthetic/styles/${name}`);
        const saved = sheet(`excel-resaved/styles/${name}`);
        for (const ref of ['A1', 'B1', 'C1']) {
            expect(original.cell(ref).style()).toBeUndefined();
            expect(saved.cell(ref).style()?.numFmt.id).toBe(0);
        }
    });
});
