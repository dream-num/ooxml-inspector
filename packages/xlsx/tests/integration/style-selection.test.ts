import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { selectCellStyleIndex } from '../../src/facade/worksheet/cell-style.js';
import { openWorkbook } from '../../src/index.js';

const fixtures = new URL('../fixtures/style-selection/', import.meta.url);
const groups = new Map<string, string[][]>();
const csv = readFileSync(new URL('readings.csv', fixtures), 'utf8');
// 本组只记录固定字符串、布尔值和数值，字段不含引号或逗号。
for (const line of csv.trim().split(/\r?\n/).slice(1)) {
    const [name, ...fields] = line.split(',');
    if (!name || fields.length !== 6) throw new Error(line);
    const rows = groups.get(name) ?? [];
    rows.push(fields);
    groups.set(name, rows);
}

function load(name: string) {
    return openWorkbook(readFileSync(new URL(`${name}.xlsx`, fixtures)));
}

// 仅用于重放本组对照实验。格式串映射限于样张中的三个内建 ID。
const formats = new Map<number, string>([
    [0, 'General'],
    [2, '0.00'],
    [9, '0%'],
] as const);

describe('Mac Excel 坐标样式对照', () => {
    it('覆盖全部输入与逐坐标读数', () => {
        expect(groups.size).toBe(16);
        expect([...groups.values()].flat()).toHaveLength(318);
        for (const rows of groups.values()) {
            expect(new Set(rows.map(([ref]) => ref)).size).toBe(rows.length);
        }
    });

    it.each([...groups.keys()])('%s 的字体标记与数字格式', (name) => {
        const missing = name === 'nostyles' || name === 'noxfs';
        const wb = load(name);
        if (missing) {
            const original = wb.worksheet('Axes');
            if (!original) throw new Error(name);
            for (const [ref] of groups.get(name) ?? []) {
                if (!ref) throw new Error(name);
                expect(selectCellStyleIndex(original.cell(ref)), ref).toBeUndefined();
            }
            if (name === 'nostyles') expect(wb.parts.styles()).toBeUndefined();
            else expect(wb.parts.styles()?.cellXfs).toHaveLength(0);
        }
        // 原件没有 XF 0 时，只有 Excel 重存副本能按索引核对。
        const target = missing ? load(`${name}-resaved`) : wb;
        const ws = target.worksheet('Axes');
        const styles = target.parts.styles();
        if (!ws || !styles) throw new Error(name);
        for (const [ref, , , bold, italic, format] of groups.get(name) ?? []) {
            if (!ref) throw new Error(name);
            const cell = ws.cell(ref);
            const index = selectCellStyleIndex(cell);
            const xf = styles.cellXfs[index ?? 0];
            if (!xf || xf.fontId === undefined || xf.numFmtId === undefined) throw new Error(ref);
            const font = styles.fonts[xf.fontId];
            if (!font) throw new Error(ref);
            const code =
                formats.get(xf.numFmtId) ??
                styles.numFmts.find((f) => f.numFmtId === xf.numFmtId)?.formatCode;
            expect([font.b ?? false, font.i ?? false, code], ref).toEqual([
                bold === 'true',
                italic === 'true',
                format,
            ]);
        }
    });

    it('重存后交叠列被拆分，合并区域的空白坐标补写独立记录', () => {
        expect(
            load('overlap-resaved')
                .worksheet('Axes')
                ?.parts.worksheet.cols.map((c) => [c.min, c.max, c.style]),
        ).toEqual([
            [2, 2, 1],
            [3, 5, 2],
        ]);
        const input = load('merged').worksheet('Axes');
        const saved = load('merged-resaved').worksheet('Axes');
        expect(input?.cell('B2').exists).toBe(false);
        expect(saved?.cell('B2').declaredStyle()?.font?.i).toBe(true);
        expect(saved?.cell('D2').declaredStyle()?.font?.b).toBe(true);
    });
});
