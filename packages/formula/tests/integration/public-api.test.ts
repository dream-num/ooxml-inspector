import { describe, expect, it } from 'vitest';

import { FormulaError, parseFormula, shiftFormula, tokenizeFormula } from '../../src/index.js';
import type { ShiftFormulaOptions } from '../../src/index.js';

describe('integration/public-api', () => {
    it('保留路径前缀和结构化引用的原文，仅偏移相邻坐标', () => {
        const prefix = String.raw`'d:\📊\O''Brien.xlsx'!`;
        const table = 'Sales[[#Data],[Net Amount]]';
        const source = `SUM(${prefix}${table},A1)`;
        expect(tokenizeFormula(source).slice(2, 4)).toEqual([
            { type: 'sheetPrefix', raw: prefix, range: { start: 4, end: 4 + prefix.length } },
            {
                type: 'structuredRef',
                raw: table,
                range: { start: 4 + prefix.length, end: 4 + prefix.length + table.length },
            },
        ]);
        expect(parseFormula(source)).toMatchObject({
            args: [
                {
                    prefix: { workbook: String.raw`d:\📊\O'Brien.xlsx` },
                    target: {
                        spec: { table: 'Sales', items: ['Data'], startColumn: 'Net Amount' },
                    },
                },
                { type: 'CellRef' },
            ],
        });
        expect(shiftFormula(source, 1, 1)).toBe(`SUM(${prefix}${table},B2)`);
    });

    it('保留路径中指定工作表的错误引用', () => {
        const source = String.raw`'C:\Fixture\[Sales.xlsx]Data'!#REF!`;
        expect(parseFormula(source)).toMatchObject({
            type: 'ScopedRef',
            prefix: { workbook: String.raw`C:\Fixture\Sales.xlsx`, sheet: 'Data', quoted: true },
            target: { type: 'ErrorLiteral', value: '#REF!' },
        });
        expect(shiftFormula(source, 1, 1)).toBe(source);
    });

    it('supports end-to-end tokenize, parse, and shift for shared-formula expansion', () => {
        const master =
            "IF(A2>0, SUM('Q1''s Data'!$A$1:B2, [1]!Sales[[#This Row],[Unit Price]]), TaxRate)";

        // 1. 词法无损不变量
        const tokens = tokenizeFormula(master);
        expect(tokens.map((t) => t.raw).join('')).toBe(master);

        // 2. AST 可安全 JSON 序列化
        const masterAst = parseFormula(master);
        expect(() => JSON.stringify(masterAst)).not.toThrow();

        // 3. 共享公式展开到下方 10 行、右侧 2 列
        const options: ShiftFormulaOptions = { maxRow: 1048576, maxCol: 16384 };
        const expanded = shiftFormula(master, 10, 2, options);
        expect(expanded).toBe(
            "IF(C12>0, SUM('Q1''s Data'!$A$1:D12, [1]!Sales[[#This Row],[Unit Price]]), TaxRate)",
        );

        // 4. 展开结果可重新解析，并校验关键引用 AST 节点
        expect(parseFormula(expanded)).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'IF' },
            args: [
                {
                    type: 'BinaryExpr',
                    op: '>',
                    left: { type: 'CellRef', col: 3, row: 12 },
                },
                {
                    type: 'CallExpr',
                    callee: { type: 'NameRef', name: 'SUM' },
                    args: [
                        {
                            type: 'ScopedRef',
                            prefix: { sheet: "Q1's Data", quoted: true },
                            target: {
                                type: 'BinaryExpr',
                                op: ':',
                                left: {
                                    type: 'CellRef',
                                    col: 1,
                                    row: 1,
                                    colAbs: true,
                                    rowAbs: true,
                                },
                                right: {
                                    type: 'CellRef',
                                    col: 4,
                                    row: 12,
                                    colAbs: false,
                                    rowAbs: false,
                                },
                            },
                        },
                        {
                            type: 'ScopedRef',
                            prefix: { workbook: '1', sheet: undefined },
                            target: {
                                type: 'StructuredRef',
                                spec: {
                                    table: 'Sales',
                                    items: ['This Row'],
                                    startColumn: 'Unit Price',
                                },
                            },
                        },
                    ],
                },
                { type: 'NameRef', name: 'TaxRate' },
            ],
        });
    });

    it('covers edge-case regressions across lexer, parser, and shift via public entry', () => {
        // 含空白的链式双前缀范围
        const spacedChained = 'Sheet2!A1: B2:Sheet2!C2';
        expect(
            tokenizeFormula(spacedChained)
                .map((t) => t.raw)
                .join(''),
        ).toBe(spacedChained);
        expect(shiftFormula(spacedChained, -1, 0)).toBe('Sheet2!#REF!:Sheet2!C1');

        // `#` 前带空白：`A:B #` / `Sheet2!A:B #` 按定义名称溢出解析，`1:3 #` / `$A:$B #` 拒绝
        expect(parseFormula('A:B #')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: { type: 'NameRef', name: 'A' },
            right: { type: 'PostfixExpr', op: '#', operand: { type: 'NameRef', name: 'B' } },
        });
        expect(parseFormula('Sheet2!A:B #')).toMatchObject({
            type: 'BinaryExpr',
            op: ':',
            left: {
                type: 'ScopedRef',
                prefix: { sheet: 'Sheet2' },
                target: { type: 'NameRef', name: 'A' },
            },
            right: { type: 'PostfixExpr', op: '#', operand: { type: 'NameRef', name: 'B' } },
        });
        for (const badSpill of ['1:3 #', 'Sheet2!1:3 #', '$A:$B #']) {
            expect(() => parseFormula(badSpill)).toThrow(FormulaError);
        }

        // 本地单工作表前缀省略表名正例 vs 3D 前缀省略表名反例
        expect(parseFormula('SUM(Sheet1![#Data])')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'SUM' },
            args: [
                {
                    type: 'ScopedRef',
                    prefix: {
                        workbook: undefined,
                        sheet: 'Sheet1',
                        endSheet: undefined,
                        quoted: false,
                    },
                    target: {
                        type: 'StructuredRef',
                        spec: {
                            workbook: undefined,
                            table: undefined,
                            items: ['Data'],
                            startColumn: undefined,
                            endColumn: undefined,
                        },
                    },
                },
            ],
        });
        expect(() => parseFormula('SUM(Sheet1:Sheet2![#Data])')).toThrow(FormulaError);

        // 超范围数字字面量保留原文 `raw`（`JSON.stringify` 中 `value` 序列化为 `null`）
        const overflowNode = parseFormula('1e309');
        expect(overflowNode).toMatchObject({
            type: 'NumberLiteral',
            value: Number.POSITIVE_INFINITY,
            raw: '1e309',
        });
        expect(JSON.parse(JSON.stringify(overflowNode))).toMatchObject({
            type: 'NumberLiteral',
            value: null,
            raw: '1e309',
        });
    });
});
