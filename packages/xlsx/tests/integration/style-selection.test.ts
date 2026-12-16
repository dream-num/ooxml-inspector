import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

function sheet(name: string) {
    const file = new URL(`../fixtures/style-selection/${name}.xlsx`, import.meta.url);
    const ws = openWorkbook(readFileSync(file)).worksheet('Axes');
    if (!ws) throw new Error(name);
    return ws;
}

describe('坐标样式选择', () => {
    it.each([
        ['adjacent', [1, 1, 2, 2]],
        ['overlap', [1, 2, 2, 2]],
        ['overlap-resaved', [1, 2, 2, 2]],
        ['reverse', [1, 1, 1, 2]],
        ['nested', [1, 4, 1, 0]],
        ['equal', [2, 2, 2, 0]],
        ['omit', [1, 0, 1, 0]],
        ['zero', [1, 0, 1, 0]],
    ] as const)('%s 按最后一条覆盖记录选列样式', (name, expected) => {
        const ws = sheet(name);
        expect(['B1', 'C1', 'D1', 'E1'].map((ref) => ws.cell(ref).style()?.index)).toEqual(
            expected,
        );
        expect(ws.cell('C2').style()?.index).toBe(0);
        expect(ws.cell('C3').style()?.numFmtId).toBe(9);
    });

    it('首条列声明与坐标选中的列样式可以不同', () => {
        const ws = sheet('omit');
        expect(ws.col('C').declaredStyle()?.index).toBe(1);
        expect(ws.cell('C1').style()?.index).toBe(0);
    });

    it.each(['merged', 'unmerged', 'merged-resaved'])('%s 逐坐标取格式，不复制左上角', (name) => {
        const ws = sheet(name);
        expect(['A2', 'B2', 'C2', 'D2'].map((ref) => ws.cell(ref).style()?.numFmtId)).toEqual([
            176, 9, 0, 2,
        ]);
    });

    it('Excel 写入合并区域各坐标的独立格式优先', () => {
        const ws = sheet('native');
        expect(ws.cell('D3').style()?.numFmt?.formatCode).toBe('0.0000');
        expect(ws.cell('E6').style()?.numFmtId).toBe(2);
    });

    it('隐藏的稀疏行列仍区分缺失、空记录及显式格式', () => {
        const ws = sheet('sparse');
        expect(
            ['Z1000', 'AA1000', 'AB1000', 'Z1001'].map((ref) => ws.cell(ref).style()?.index),
        ).toEqual([2, 0, 4, 1]);
    });

    it('文本、布尔值与公式记录省略 s 时都选 XF 0', () => {
        const ws = sheet('values');
        for (const cell of ws.range('A1:D4').iterCells())
            expect(cell.style()?.index, cell.ref).toBe(0);
    });

    it.each(['nostyles', 'noxfs'])('%s 缺少默认 XF 时不构造记录', (name) => {
        const original = sheet(name);
        const saved = sheet(`${name}-resaved`);
        for (const ref of ['A1', 'B1', 'C1']) {
            expect(original.cell(ref).style()).toBeUndefined();
            expect(saved.cell(ref).style()?.numFmtId).toBe(0);
        }
    });
});
