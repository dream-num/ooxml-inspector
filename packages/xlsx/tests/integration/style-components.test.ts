import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

const fixtures = new URL('../fixtures/style-components/', import.meta.url);
const readings = readFileSync(new URL('readings.tsv', fixtures), 'utf8')
    .trim()
    .split('\n')
    .slice(1);
const cases = new Map<string, string[][]>();
for (const line of readings) {
    const [name, ...fields] = line.split('\t');
    if (!name || fields.length !== 17) throw new Error(line);
    const rows = cases.get(name) ?? [];
    rows.push(fields);
    cases.set(name, rows);
}

function load(name: string) {
    return openWorkbook(readFileSync(new URL(`${name}.xlsx`, fixtures)));
}

// 仅覆盖本组样张用到的格式与默认颜色，按 Excel 对象模型的读数比较。
const formats = new Map([
    [0, 'General'],
    [2, '0.00'],
    [9, '0%'],
    [10, '0.00%'],
]);

describe('Excel 样式组件对照', () => {
    it('覆盖所有样张与坐标', () => {
        expect(cases.size).toBe(18);
        expect(readings).toHaveLength(143);
        for (const rows of cases.values())
            expect(new Set(rows.map(([ref]) => ref)).size).toBe(rows.length);
    });

    it.each([...cases.keys()])('%s 按坐标选取一个 XF 后与 Excel 读数对照', (name) => {
        const wb = load(name);
        const ws = wb.worksheetAt(0);
        const styles = wb.parts.styles();
        if (!ws || !styles) throw new Error(name);
        for (const [ref, , , ...expected] of cases.get(name) ?? []) {
            if (!ref) throw new Error(name);
            const cell = ws.cell(ref);
            const row = ws.row(cell.row).partModel;
            const col = ws.parts.worksheet.cols.findLast(
                (c) => c.min <= cell.col && cell.col <= c.max,
            );
            const index = cell.exists ? cell.partModel?.s : row?.customFormat ? row.s : col?.style;
            const xf = styles.cellXfs[index ?? 0];
            if (!xf) throw new Error(ref);
            const font = styles.fonts[xf.fontId ?? 0];
            const fill = styles.fills[xf.fillId ?? 0]?.patternFill;
            const border = styles.borders[xf.borderId ?? 0];
            if (!font || !fill || !border) throw new Error(ref);
            const edge = border.bottom;
            const code =
                formats.get(xf.numFmtId ?? 0) ??
                styles.numFmts
                    .find((f) => f.numFmtId === xf.numFmtId)
                    ?.formatCode.replaceAll('\\', '');
            const report = name === 'report';
            const actual = [
                font.b ?? false,
                font.color?.rgb?.slice(-6) ?? '000000',
                fill.patternType === 'solid',
                fill.fgColor?.rgb?.slice(-6) ?? 'FFFFFF',
                code,
                !!edge?.style,
                edge?.style === (report ? 'double' : 'medium'),
                edge?.color?.rgb?.slice(-6) ?? '-',
                xf.alignment?.horizontal === 'center',
                xf.alignment?.wrapText ?? false,
                xf.protection?.locked ?? true,
                ...(report ? [font.sz, font.i ?? false, font.strike ?? false] : ['-', '-', '-']),
            ];
            expect(actual.map(String), ref).toEqual(expected);
        }
    });

    it.each(['CRX', 'CXR', 'RCX', 'RXC', 'XCR', 'XRC'])('%s 的交点在文件中已有独立样式', (name) => {
        const ws = load(name).worksheet('Mix');
        if (!ws) throw new Error(name);
        expect(ws.cell('B4').declaredStyle()).toMatchObject({
            font: { b: true, color: { rgb: 'FF0066CC' } },
            fill: { patternFill: { fgColor: { rgb: 'FFFFE699' } } },
            border: { bottom: { style: 'medium', color: { rgb: 'FFC00000' } } },
            alignment: { horizontal: 'center', wrapText: true },
            protection: { locked: false },
            partModel: { numFmtId: 2 },
        });
        expect(ws.cell('D4').partModel?.s).toBeDefined();
        expect(ws.cell('D4').partModel?.s).toBe(ws.cell('E4').partModel?.s);
    });

    it('保留未分配、未标样式、显式零和空记录的区别', () => {
        const ws = load('paths').worksheet('Mix');
        if (!ws) throw new Error('Mix');
        expect(ws.cell('B4').exists).toBe(false);
        expect(ws.cell('C4').exists).toBe(true);
        expect(ws.cell('C4').partModel?.s).toBeUndefined();
        expect(ws.cell('D4').partModel?.s).toBe(0);
        expect(ws.cell('E4').exists).toBe(true);
        expect(ws.cell('E4').partModel?.s).toBeUndefined();
    });

    it('报表保留日期、负数、百分比、合计和删除线的直接声明', () => {
        const ws = load('report').worksheet('Report');
        if (!ws) throw new Error('Report');
        expect(ws.cell('A2').declaredStyle()?.numFmt?.formatCode).toBe(String.raw`yyyy\-mm\-dd`);
        const amount = ws.cell('B2').declaredStyle()?.numFmt;
        expect(amount?.formatCode).toBe(String.raw`#,##0.00;[Red]\(#,##0.00\)`);
        expect(ws.cell('C2').declaredStyle()).toMatchObject({
            partModel: { numFmtId: 10 },
            protection: { locked: false },
        });
        expect(ws.cell('B3').declaredStyle()?.numFmt).toEqual(amount);
        expect(ws.cell('B3').declaredStyle()?.border?.bottom?.style).toBe('double');
        expect(ws.cell('A5').declaredStyle()?.font).toMatchObject({ i: true, strike: true });
    });
});
