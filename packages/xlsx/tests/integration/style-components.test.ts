import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

function load(name: string) {
    const file = new URL(`../fixtures/${name}.xlsx`, import.meta.url);
    const wb = openWorkbook(readFileSync(file));
    const ws = wb.worksheetAt(0);
    if (!ws) throw new Error(name);
    return { wb, ws };
}

describe('单元格样式组件', () => {
    it.each([
        ['excel-native/styles/order-column-row-cell', 'FFC00000', 'FFC6EFCE', 9],
        ['excel-native/styles/order-row-column-cell', 'FFC00000', 'FFC6EFCE', 9],
        ['excel-native/styles/order-column-cell-row', 'FFC00000', 'FFFFE699', 9],
        ['excel-native/styles/order-row-cell-column', 'FF0066CC', 'FFC6EFCE', 2],
        ['excel-native/styles/order-cell-column-row', 'FF0066CC', 'FFFFE699', 2],
        ['excel-native/styles/order-cell-row-column', 'FF0066CC', 'FFFFE699', 2],
    ] as const)('%s 交点的各项格式来自同一条 XF', (name, font, fill, numFmtId) => {
        const { ws } = load(name);
        expect(ws.cell('B4').style()).toMatchObject({
            font: { bold: true, color: { rgb: '0066CC' } },
            fill: { patternFill: { fgColor: { rgb: 'FFFFE699' } } },
            border: { bottom: { style: 'medium', color: { rgb: 'FFC00000' } } },
            alignment: { horizontal: 'center', wrapText: true },
            protection: { locked: false },
            numFmt: { id: 2 },
        });
        expect(ws.cell('C4').style()).toMatchObject({
            font: { color: { rgb: font.slice(2) } },
            fill: { patternFill: { fgColor: { rgb: fill } } },
            numFmt: { id: numFmtId },
        });
        expect(ws.cell('D4').partModel?.s).toBeDefined();
        expect(ws.cell('D4').style()).toBe(ws.cell('E4').style());
    });

    it.each([
        ['synthetic/styles/missing-cell', 3],
        ['synthetic/styles/disabled-row-style', 1],
        ['synthetic/styles/empty-cell', 0],
        ['synthetic/styles/empty-cell-zero-style', 0],
    ] as const)('%s 区分缺失与空记录', (name, index) => {
        expect(load(name).ws.cell('D4').style()?.index).toBe(index);
    });

    it.each([
        ['synthetic/styles/border-only-explicit-zero', 0, 0],
        ['synthetic/styles/border-only-omitted-ids', 0, 0],
        ['synthetic/styles/omitted-font', 0, 2],
        ['synthetic/styles/omitted-fill', 1, 0],
    ] as const)('%s 缺省组件不从行列补齐', (name, fontId, fillId) => {
        const { wb, ws } = load(name);
        const styles = wb.parts.styles();
        if (!styles) throw new Error(name);
        const style = ws.cell('B4').style();
        expect(style?.font?.partModel).toBe(styles.fonts[fontId]);
        expect(style?.fill).toBe(styles.fills[fillId]);
        expect(style?.border?.bottom?.style).toBe('medium');
        if (name === 'synthetic/styles/border-only-omitted-ids')
            expect(ws.cell('B4').declaredStyle()?.font).toBeUndefined();
    });

    it.each([
        ['synthetic/styles/cell-record-variants', 1],
        ['synthetic/styles/omitted-row-components', 1],
        ['synthetic/styles/overlapping-columns-with-rows', 3],
    ] as const)('%s 查询不改变稀疏坐标', (name, colIndex) => {
        const { ws } = load(name);
        const refs = [...ws.iterCells()].map((cell) => cell.ref);
        const range = ws.usedRange()?.ref;
        expect(ws.cell('B4').declaredStyle()).toBeUndefined();
        expect(ws.cell('B4').style()?.index).toBe(3);
        expect(ws.cell('B4').style()?.numFmt.id).toBe(0);
        expect(ws.cell('B5').style()?.index).toBe(colIndex);
        for (const ref of ['C4', 'D4', 'E4']) expect(ws.cell(ref).style()?.index).toBe(0);
        expect([...ws.iterCells()].map((cell) => cell.ref)).toEqual(refs);
        expect(ws.usedRange()?.ref).toBe(range);
        expect(ws.cell('B4').exists).toBe(false);
    });

    it('报表的表头、日期、负数、百分比、合计和删除线', () => {
        const { ws } = load('excel-native/styles/report-formats');
        expect(ws.cell('A1').style()?.font).toMatchObject({
            bold: true,
            size: 14,
            color: { rgb: 'FFFFFF' },
        });
        expect(ws.cell('A2').style()?.numFmt.formatCode).toBe(String.raw`yyyy\-mm\-dd`);
        const amount = ws.cell('B2').style()?.numFmt;
        expect(amount?.formatCode).toBe(String.raw`#,##0.00;[Red]\(#,##0.00\)`);
        expect(ws.cell('C2').style()).toMatchObject({
            numFmt: { id: 10 },
            protection: { locked: false },
        });
        expect(ws.cell('B3').style()?.numFmt).toBe(amount);
        expect(ws.cell('B3').style()?.border?.bottom?.style).toBe('double');
        expect(ws.cell('A5').style()?.font).toMatchObject({ italic: true, strike: true });
    });
});
