import { describe, expect, it } from 'vitest';

import { parseFormula } from '../../../src/parser/index.js';

describe('parser/literals-calls', () => {
    it('parses numbers, escaped strings, case-insensitive booleans, and error literals', () => {
        expect(parseFormula('1.5E-1')).toEqual({
            type: 'NumberLiteral',
            value: 0.15,
            raw: '1.5E-1',
            range: { start: 0, end: 6 },
        });
        expect(parseFormula('.5')).toMatchObject({ type: 'NumberLiteral', value: 0.5, raw: '.5' });
        expect(parseFormula('5.')).toMatchObject({ type: 'NumberLiteral', value: 5, raw: '5.' });
        // 超出 IEEE 754 有限范围的数字字面量保留 raw 原文，不抛错，且安全支持 JSON.stringify
        const huge = parseFormula('1e309');
        expect(huge).toEqual({
            type: 'NumberLiteral',
            value: Number.POSITIVE_INFINITY,
            raw: '1e309',
            range: { start: 0, end: 5 },
        });
        expect(JSON.parse(JSON.stringify(huge))).toMatchObject({
            type: 'NumberLiteral',
            value: null,
            raw: '1e309',
        });
        const hugeArr = parseFormula('{1e309}');
        expect(JSON.parse(JSON.stringify(hugeArr))).toMatchObject({
            type: 'ArrayLiteral',
            rows: [[{ type: 'NumberLiteral', value: null, raw: '1e309' }]],
        });
        expect(parseFormula('"a""b"')).toEqual({
            type: 'StringLiteral',
            value: 'a"b',
            raw: '"a""b"',
            range: { start: 0, end: 6 },
        });
        expect(parseFormula('true')).toEqual({
            type: 'BooleanLiteral',
            value: true,
            raw: 'true',
            range: { start: 0, end: 4 },
        });
        expect(parseFormula('FALSE')).toEqual({
            type: 'BooleanLiteral',
            value: false,
            raw: 'FALSE',
            range: { start: 0, end: 5 },
        });
        expect(parseFormula('#GETTING_DATA')).toEqual({
            type: 'ErrorLiteral',
            value: '#GETTING_DATA',
            range: { start: 0, end: 13 },
        });
        expect(parseFormula('#spill!')).toEqual({
            type: 'ErrorLiteral',
            value: '#spill!',
            range: { start: 0, end: 7 },
        });
    });

    it('parses rectangular array literals including signed numbers and mixed constants', () => {
        expect(parseFormula('{-1,+2,3;"a""b",TRUE,#N/A}')).toEqual({
            type: 'ArrayLiteral',
            rows: [
                [
                    {
                        type: 'UnaryExpr',
                        op: '-',
                        operand: {
                            type: 'NumberLiteral',
                            value: 1,
                            raw: '1',
                            range: { start: 2, end: 3 },
                        },
                        range: { start: 1, end: 3 },
                    },
                    {
                        type: 'UnaryExpr',
                        op: '+',
                        operand: {
                            type: 'NumberLiteral',
                            value: 2,
                            raw: '2',
                            range: { start: 5, end: 6 },
                        },
                        range: { start: 4, end: 6 },
                    },
                    {
                        type: 'NumberLiteral',
                        value: 3,
                        raw: '3',
                        range: { start: 7, end: 8 },
                    },
                ],
                [
                    {
                        type: 'StringLiteral',
                        value: 'a"b',
                        raw: '"a""b"',
                        range: { start: 9, end: 15 },
                    },
                    {
                        type: 'BooleanLiteral',
                        value: true,
                        raw: 'TRUE',
                        range: { start: 16, end: 20 },
                    },
                    {
                        type: 'ErrorLiteral',
                        value: '#N/A',
                        range: { start: 21, end: 25 },
                    },
                ],
            ],
            range: { start: 0, end: 26 },
        });
    });

    it('disambiguates LOG10 / TRUE calls from cell/boolean literals and preserves missing args', () => {
        expect(parseFormula('LOG10(100)')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'LOG10' },
            args: [{ type: 'NumberLiteral', value: 100 }],
        });
        expect(parseFormula('LOG10')).toMatchObject({
            type: 'CellRef',
            col: 8509,
            row: 10,
            raw: 'LOG10',
        });
        expect(parseFormula('TRUE()')).toEqual({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'TRUE', range: { start: 0, end: 4 } },
            args: [],
            range: { start: 0, end: 6 },
        });
        expect(parseFormula('F(   )')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'F' },
            args: [],
        });

        // 省略参数槽位
        expect(parseFormula('F(,)')).toEqual({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'F', range: { start: 0, end: 1 } },
            args: [
                { type: 'MissingArg', range: { start: 2, end: 2 } },
                { type: 'MissingArg', range: { start: 3, end: 3 } },
            ],
            range: { start: 0, end: 4 },
        });
        expect(parseFormula('F(1,)')).toMatchObject({
            type: 'CallExpr',
            args: [
                { type: 'NumberLiteral', value: 1 },
                { type: 'MissingArg', range: { start: 4, end: 4 } },
            ],
        });
        expect(parseFormula('INDEX(A1:E1,,3)')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'INDEX' },
            args: [
                { type: 'BinaryExpr', op: ':' },
                { type: 'MissingArg', range: { start: 12, end: 12 } },
                { type: 'NumberLiteral', value: 3 },
            ],
        });
        // 括号内联合 `,` 保持为单个参数内的 BinaryExpr(',')
        expect(parseFormula('SUM((A1,B1))')).toMatchObject({
            type: 'CallExpr',
            args: [
                {
                    type: 'GroupExpr',
                    expr: {
                        type: 'BinaryExpr',
                        op: ',',
                        left: { type: 'CellRef', raw: 'A1' },
                        right: { type: 'CellRef', raw: 'B1' },
                    },
                },
            ],
        });
    });

    it('supports LET, _xlfn prefixes, and chained higher-order calls', () => {
        expect(parseFormula('LET(x,10,x*2)')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'LET' },
            args: [
                { type: 'NameRef', name: 'x' },
                { type: 'NumberLiteral', value: 10 },
                { type: 'BinaryExpr', op: '*' },
            ],
        });
        expect(parseFormula('_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(5)')).toMatchObject({
            type: 'CallExpr',
            callee: {
                type: 'CallExpr',
                callee: { type: 'NameRef', name: '_xlfn.LAMBDA' },
            },
            args: [{ type: 'NumberLiteral', value: 5 }],
        });
        expect(parseFormula('(LAMBDA(x,x))(1)')).toMatchObject({
            type: 'CallExpr',
            callee: {
                type: 'GroupExpr',
                expr: { type: 'CallExpr' },
            },
            args: [{ type: 'NumberLiteral', value: 1 }],
        });
        // 函数参数内同时支持比较、算术、文本拼接与括号内联合
        expect(parseFormula('IF(A1+1=B1*2, (C1:D1,E1:F1), A1&"x")')).toMatchObject({
            type: 'CallExpr',
            callee: { type: 'NameRef', name: 'IF' },
            args: [
                { type: 'BinaryExpr', op: '=' },
                { type: 'GroupExpr', expr: { type: 'BinaryExpr', op: ',' } },
                { type: 'BinaryExpr', op: '&' },
            ],
        });
    });
});
