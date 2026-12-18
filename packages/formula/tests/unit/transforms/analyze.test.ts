import { describe, expect, it } from 'vitest';

import { parseFormula } from '../../../src/parser/index.js';
import type { BinaryExpr } from '../../../src/parser/index.js';
import {
    collectReferences,
    extractStaticRange,
    walkFormula,
} from '../../../src/transforms/index.js';

describe('transforms/analyze', () => {
    it('extracts normalized StaticRange for single cells, rectangles, rows, cols, and ScopedRef wrappers', () => {
        expect(extractStaticRange(parseFormula('B3'))).toEqual({
            prefix: undefined,
            startRow: 3,
            endRow: 3,
            startCol: 2,
            endCol: 2,
            range: { start: 0, end: 2 },
        });

        // 倒置端点按 min/max 规范化
        expect(extractStaticRange(parseFormula('$D$5:B2'))).toEqual({
            prefix: undefined,
            startRow: 2,
            endRow: 5,
            startCol: 2,
            endCol: 4,
            range: { start: 0, end: 7 },
        });

        expect(extractStaticRange(parseFormula('10:3'))).toEqual({
            prefix: undefined,
            startRow: 3,
            endRow: 10,
            startCol: undefined,
            endCol: undefined,
            range: { start: 0, end: 4 },
        });

        expect(extractStaticRange(parseFormula('$C:A'))).toEqual({
            prefix: undefined,
            startRow: undefined,
            endRow: undefined,
            startCol: 1,
            endCol: 3,
            range: { start: 0, end: 4 },
        });

        expect(extractStaticRange(parseFormula("'Q1''s Data'!C4:A2"))).toEqual({
            prefix: {
                workbook: undefined,
                sheet: "Q1's Data",
                endSheet: undefined,
                quoted: true,
            },
            startRow: 2,
            endRow: 4,
            startCol: 1,
            endCol: 3,
            range: { start: 0, end: 18 },
        });

        expect(extractStaticRange(parseFormula('Sheet1:Sheet3!2:5'))).toEqual({
            prefix: {
                workbook: undefined,
                sheet: 'Sheet1',
                endSheet: 'Sheet3',
                quoted: false,
            },
            startRow: 2,
            endRow: 5,
            startCol: undefined,
            endCol: undefined,
            range: { start: 0, end: 17 },
        });

        // 单个 RowRef / ColRef 子节点也可提取为单行 / 单列 StaticRange
        const rowRangeNode = parseFormula('2:5') as BinaryExpr;
        expect(extractStaticRange(rowRangeNode.left)).toEqual({
            prefix: undefined,
            startRow: 2,
            endRow: 2,
            startCol: undefined,
            endCol: undefined,
            range: { start: 0, end: 1 },
        });
        const colRangeNode = parseFormula('B:D') as BinaryExpr;
        expect(extractStaticRange(colRangeNode.right)).toEqual({
            prefix: undefined,
            startRow: undefined,
            endRow: undefined,
            startCol: 4,
            endCol: 4,
            range: { start: 2, end: 3 },
        });
    });

    it('returns undefined from extractStaticRange for non-static, grouped, chained, or dual-prefixed nodes', () => {
        expect(extractStaticRange(parseFormula('(A1:B2)'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('A1#'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('@A1:A5'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('A1:B1:C1'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('Sheet2!A1:Sheet2!B2'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('A1:INDEX(B:B,1)'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('MyName'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('Table1[Amount]'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('[1]!Table1[Amount]'))).toBeUndefined();
        expect(extractStaticRange(parseFormula('Sheet2!#REF!'))).toBeUndefined();
    });

    it('collects references in source order without duplicating endpoints of static ranges', () => {
        const source =
            'SUM(A1:B2, Sheet2!C3:D4, MyName, Sheet2!LocalName, Table1[Col], [1]!Table1[Col], [1]Sales[Amt], Sheet1![#Data], [1]!MyUDF(E5), Sheet2!#REF!, {1,2;3,4})';
        const refs = collectReferences(parseFormula(source));

        expect(refs).toEqual([
            {
                type: 'staticRange',
                ref: {
                    prefix: undefined,
                    startRow: 1,
                    endRow: 2,
                    startCol: 1,
                    endCol: 2,
                    range: { start: 4, end: 9 },
                },
            },
            {
                type: 'staticRange',
                ref: {
                    prefix: {
                        workbook: undefined,
                        sheet: 'Sheet2',
                        endSheet: undefined,
                        quoted: false,
                    },
                    startRow: 3,
                    endRow: 4,
                    startCol: 3,
                    endCol: 4,
                    range: { start: 11, end: 23 },
                },
            },
            {
                type: 'name',
                prefix: undefined,
                name: 'MyName',
                range: { start: 25, end: 31 },
            },
            {
                type: 'name',
                prefix: {
                    workbook: undefined,
                    sheet: 'Sheet2',
                    endSheet: undefined,
                    quoted: false,
                },
                name: 'LocalName',
                range: { start: 33, end: 49 },
            },
            {
                type: 'structured',
                prefix: undefined,
                spec: {
                    workbook: undefined,
                    table: 'Table1',
                    items: [],
                    startColumn: 'Col',
                    endColumn: undefined,
                },
                range: { start: 51, end: 62 },
            },
            {
                type: 'structured',
                prefix: {
                    workbook: '1',
                    sheet: undefined,
                    endSheet: undefined,
                    quoted: false,
                },
                spec: {
                    workbook: undefined,
                    table: 'Table1',
                    items: [],
                    startColumn: 'Col',
                    endColumn: undefined,
                },
                range: { start: 64, end: 79 },
            },
            {
                type: 'structured',
                prefix: undefined,
                spec: {
                    workbook: '1',
                    table: 'Sales',
                    items: [],
                    startColumn: 'Amt',
                    endColumn: undefined,
                },
                range: { start: 81, end: 94 },
            },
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
                range: { start: 96, end: 110 },
            },
            {
                type: 'name',
                prefix: {
                    workbook: '1',
                    sheet: undefined,
                    endSheet: undefined,
                    quoted: false,
                },
                name: 'MyUDF',
                range: { start: 112, end: 121 },
            },
            {
                type: 'staticRange',
                ref: {
                    prefix: undefined,
                    startRow: 5,
                    endRow: 5,
                    startCol: 5,
                    endCol: 5,
                    range: { start: 122, end: 124 },
                },
            },
        ]);

        // 保留重复出现、正确拆解链式范围与双前缀范围、并深入高阶调用 callee
        const complexRefs = collectReferences(
            parseFormula(
                'A1+A1+SUM(A1:B1:C1, Sheet2!A1:Sheet2!B2, A1:INDEX(B:B,1))+LAMBDA(x,x+D1)(E2)',
            ),
        );
        expect(
            complexRefs.map((r) =>
                r.type === 'staticRange'
                    ? `range:${r.ref.startRow ?? ''}..${r.ref.endRow ?? ''}/${r.ref.startCol ?? ''}..${r.ref.endCol ?? ''}`
                    : `${r.type}:${r.type === 'name' ? r.name : (r.spec.table ?? '')}`,
            ),
        ).toEqual([
            'range:1..1/1..1',
            'range:1..1/1..1',
            'range:1..1/1..2',
            'range:1..1/3..3',
            'range:1..1/1..1',
            'range:2..2/2..2',
            'range:1..1/1..1',
            'range:../2..2',
            'name:x',
            'name:x',
            'range:1..1/4..4',
            'range:2..2/5..5',
        ]);
    });

    it('walks AST in strict preorder including array items, missing args, and wide chains', () => {
        const visited: string[] = [];
        walkFormula(parseFormula('SUM((Sheet1!A1#), , {-1,"x"})'), (node) => {
            visited.push(node.type);
        });
        expect(visited).toEqual([
            'CallExpr',
            'NameRef',
            'GroupExpr',
            'PostfixExpr',
            'ScopedRef',
            'CellRef',
            'MissingArg',
            'ArrayLiteral',
            'UnaryExpr',
            'NumberLiteral',
            'StringLiteral',
        ]);

        // 超长左结合链迭代遍历不爆栈
        const wideChain = Array.from({ length: 2000 }, () => '1').join('+');
        let count = 0;
        walkFormula(parseFormula(wideChain), () => {
            count += 1;
        });
        // 2000 个 NumberLiteral + 1999 个 BinaryExpr
        expect(count).toBe(3999);
    });
});
