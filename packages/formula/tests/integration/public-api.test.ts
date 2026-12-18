import { describe, expect, it } from 'vitest';

import {
    FormulaError,
    collectReferences,
    extractStaticRange,
    parseFormula,
    shiftFormula,
    tokenizeFormula,
    walkFormula,
} from '../../src/index.js';

describe('integration/public-api', () => {
    it('supports end-to-end tokenize, parse, shift, and reference analysis for shared-formula expansion', () => {
        const master =
            "IF(A2>0, SUM('Q1''s Data'!$A$1:B2, [1]!Sales[[#This Row],[Unit Price]]), TaxRate)";

        // 1. 词法无损不变量
        const tokens = tokenizeFormula(master);
        expect(tokens.map((t) => t.raw).join('')).toBe(master);

        // 2. AST 可安全 JSON 序列化
        const masterAst = parseFormula(master);
        expect(() => JSON.stringify(masterAst)).not.toThrow();

        // 3. 共享公式展开到下方 10 行、右侧 2 列
        const expanded = shiftFormula(master, 10, 2);
        expect(expanded).toBe(
            "IF(C12>0, SUM('Q1''s Data'!$A$1:D12, [1]!Sales[[#This Row],[Unit Price]]), TaxRate)",
        );

        // 4. 展开结果可重新解析并提取正确引用
        const expandedAst = parseFormula(expanded);
        const refs = collectReferences(expandedAst);
        expect(refs).toHaveLength(4);
        expect(refs[0]).toMatchObject({
            type: 'staticRange',
            ref: { startRow: 12, endRow: 12, startCol: 3, endCol: 3 },
        });
        expect(refs[1]).toMatchObject({
            type: 'staticRange',
            ref: {
                prefix: { sheet: "Q1's Data", quoted: true },
                startRow: 1,
                endRow: 12,
                startCol: 1,
                endCol: 4,
            },
        });
        expect(refs[2]).toMatchObject({
            type: 'structured',
            prefix: { workbook: '1', sheet: undefined },
            spec: { table: 'Sales', items: ['This Row'], startColumn: 'Unit Price' },
        });
        expect(refs[3]).toMatchObject({
            type: 'name',
            prefix: undefined,
            name: 'TaxRate',
        });

        // 5. extractStaticRange 与 walkFormula 经公开入口协作
        const single = parseFormula('Sheet2!B5:A2');
        expect(extractStaticRange(single)).toMatchObject({
            prefix: { sheet: 'Sheet2' },
            startRow: 2,
            endRow: 5,
            startCol: 1,
            endCol: 2,
        });
        let nodeCount = 0;
        walkFormula(expandedAst, () => {
            nodeCount += 1;
        });
        expect(nodeCount).toBeGreaterThan(10);
    });

    it('covers edge-case regressions across lexer, parser, and transforms via public entry', () => {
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
        expect(collectReferences(parseFormula('SUM(Sheet1![#Data])'))).toEqual([
            {
                type: 'structured',
                prefix: {
                    workbook: undefined,
                    sheet: 'Sheet1',
                    endSheet: undefined,
                    quoted: false,
                },
                spec: {
                    workbook: undefined,
                    table: undefined,
                    items: ['Data'],
                    startColumn: undefined,
                    endColumn: undefined,
                },
                range: { start: 4, end: 18 },
            },
        ]);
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
