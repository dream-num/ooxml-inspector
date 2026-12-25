import { describe, expect, it } from 'vitest';

import { parseFormula } from '../../../src/parser/index.js';
import type { ParseFormulaOptions } from '../../../src/parser/index.js';
import { FormulaError } from '../../../src/primitives/index.js';
import type { FormulaErrorCode } from '../../../src/primitives/index.js';

function expectParseError(
    source: string,
    code: FormulaErrorCode,
    options?: ParseFormulaOptions,
): FormulaError {
    try {
        parseFormula(source, options);
        throw new Error(`Expected FormulaError(${code}) for "${source}"`);
    } catch (err) {
        expect(err).toBeInstanceOf(FormulaError);
        const formulaErr = err as FormulaError;
        expect(formulaErr.code).toBe(code);
        return formulaErr;
    }
}

describe('parser/errors', () => {
    it('rejects empty formulas, leading "=", trailing tokens, and malformed parens/calls', () => {
        expect(expectParseError('', 'EMPTY_FORMULA').range).toEqual({ start: 0, end: 0 });
        expect(expectParseError('   \t\n', 'EMPTY_FORMULA').range).toEqual({ start: 0, end: 5 });

        expect(expectParseError('=A1', 'UNEXPECTED_TOKEN').range).toEqual({ start: 0, end: 1 });
        expect(expectParseError('A1+1)', 'UNEXPECTED_TOKEN').range).toEqual({ start: 4, end: 5 });
        expect(expectParseError('()', 'UNEXPECTED_TOKEN').range).toEqual({ start: 0, end: 2 });
        expect(expectParseError('(A1', 'UNEXPECTED_TOKEN').range).toEqual({ start: 3, end: 3 });
        expect(expectParseError('SUM(A1', 'UNEXPECTED_TOKEN').range).toEqual({ start: 6, end: 6 });
        expect(expectParseError('1 2', 'UNEXPECTED_TOKEN').range).toEqual({ start: 2, end: 3 });
        // 仅 `#REF!` 可参与空白交集，其余错误字面量如 `#DIV/0!` 不可
        expectParseError('#DIV/0! B1', 'UNEXPECTED_TOKEN');
        expectParseError('B1 #DIV/0!', 'UNEXPECTED_TOKEN');
        // 自定义超大 maxCol 下，未配对成整列范围的 TRUE / FALSE 不得开启空白交集
        expectParseError('A1 TRUE:B1', 'UNEXPECTED_TOKEN', { maxCol: 1_000_000 });
        expectParseError('A1 FALSE:B1', 'UNEXPECTED_TOKEN', { maxCol: 3_000_000 });
        expect(expectParseError('1(2)', 'UNEXPECTED_TOKEN').range).toEqual({ start: 1, end: 2 });
        expect(expectParseError('$A$1(2)', 'UNEXPECTED_TOKEN').range).toEqual({ start: 4, end: 5 });
        expect(expectParseError('[1]!Table1[Amount](1)', 'UNEXPECTED_TOKEN').range).toEqual({
            start: 18,
            end: 19,
        });
        expect(expectParseError('A1+', 'UNEXPECTED_TOKEN').range).toEqual({ start: 3, end: 3 });
        expect(expectParseError('Sheet1! A1', 'UNEXPECTED_TOKEN').range).toEqual({
            start: 7,
            end: 8,
        });
        expect(expectParseError('Sheet1!', 'UNEXPECTED_TOKEN').range).toEqual({
            start: 7,
            end: 7,
        });
    });

    it('rejects invalid references, standalone $A/$1, out-of-bounds $ refs, and bad ":" endpoints', () => {
        expectParseError('$XFE1', 'INVALID_REFERENCE');
        expectParseError('A$1048577', 'INVALID_REFERENCE');
        expectParseError('$A', 'INVALID_REFERENCE');
        expectParseError('$1', 'INVALID_REFERENCE');
        expectParseError('SUM($A)', 'INVALID_REFERENCE');
        expectParseError('SUM($1)', 'INVALID_REFERENCE');
        expectParseError('$A:B1', 'INVALID_REFERENCE');
        expectParseError('$1:A1', 'INVALID_REFERENCE');
        expectParseError('1:1048577', 'INVALID_REFERENCE');
        expectParseError('0:3', 'INVALID_REFERENCE');
        expectParseError('1.5:3', 'INVALID_REFERENCE');
        expectParseError('1:A1', 'INVALID_REFERENCE');
        expectParseError('A1:1', 'INVALID_REFERENCE');
        expectParseError('Sheet2!1', 'INVALID_REFERENCE');
        expectParseError('Sheet2!#DIV/0!', 'INVALID_REFERENCE');
        expectParseError('Sheet2!TRUE', 'INVALID_REFERENCE');
        expectParseError('[1]!A1', 'INVALID_REFERENCE');
        expectParseError('[1]!TRUE', 'INVALID_REFERENCE');
        expectParseError('B$2', 'INVALID_REFERENCE', { maxCol: 1 });
        expectParseError('A$10', 'INVALID_REFERENCE', { maxRow: 9 });
        expectParseError('1:3#', 'INVALID_REFERENCE');
        expectParseError('$1:$3#', 'INVALID_REFERENCE');
        expectParseError('Sheet2!1:3#', 'INVALID_REFERENCE');
        expectParseError('1:3:5#', 'INVALID_REFERENCE');
        expectParseError('1:2:4:5#', 'INVALID_REFERENCE');
        expectParseError('A1:5#', 'INVALID_REFERENCE');
        expectParseError('5#:A1', 'INVALID_REFERENCE');
        expectParseError('$A:$B#', 'INVALID_REFERENCE');
        expectParseError('$A:B#', 'INVALID_REFERENCE');
        expectParseError('A:$B#', 'INVALID_REFERENCE');
        // 非成对链式行/列端点、`#REF!:4` 与 ECMA-376 §18.17.2.5 受限单字母名称 `C`/`R` 均在 Excel XML 中触发修复弹窗，拒绝
        expectParseError('1:3:5', 'INVALID_REFERENCE');
        expectParseError('1:3:$5', 'INVALID_REFERENCE');
        expectParseError('Sheet2!1:3:5', 'INVALID_REFERENCE');
        expectParseError('A:B:$C', 'INVALID_REFERENCE');
        expectParseError('Sheet2!A:B:$C', 'INVALID_REFERENCE');
        expectParseError('SUM(C)', 'INVALID_REFERENCE');
        expectParseError('SUM(R)', 'INVALID_REFERENCE');
        expectParseError('SUM(A:B:C)', 'INVALID_REFERENCE');
        expectParseError('SUM(Sheet2!A:B:C)', 'INVALID_REFERENCE');
        expectParseError('SUM(A:B:R)', 'INVALID_REFERENCE');
        expectParseError('[1]!C', 'INVALID_REFERENCE');
        expectParseError('Sheet2!R', 'INVALID_REFERENCE');
        expectParseError('#REF!:4', 'INVALID_REFERENCE');
        expectParseError('4:#REF!', 'INVALID_REFERENCE');
        expectParseError('Sheet2!1:2:4:1048577', 'INVALID_REFERENCE');
        expectParseError('Sheet2!A:B:D:$XFE', 'INVALID_REFERENCE');
        expectParseError('Sheet1:Sheet2!Table1[Amount]', 'INVALID_REFERENCE');
        expectParseError('[1]Sheet1:Sheet2!Table1[Amount]', 'INVALID_REFERENCE');
        expectParseError('[1]![#Data]', 'INVALID_REFERENCE');
        expectParseError('[1]Sheet1![#Data]', 'INVALID_REFERENCE');
        expectParseError('[1]![]', 'INVALID_REFERENCE');
        expectParseError('[1]![1]Table1[Amount]', 'INVALID_REFERENCE');
        expectParseError('Sheet1![1]Table1[Amount]', 'INVALID_REFERENCE');
    });

    it('路径前缀与索引前缀沿用相同的外部引用限制', () => {
        for (const prefix of ['[1]!', String.raw`'C:\Sales.xlsx'!`]) {
            for (const target of ['[Amount]', '[#Data]', '[1]Sales[Amount]', 'A1']) {
                expect(expectParseError(prefix + target, 'INVALID_REFERENCE').range).toEqual({
                    start: prefix.length,
                    end: prefix.length + target.length,
                });
            }
            expectParseError(prefix, 'UNEXPECTED_TOKEN');
            expectParseError(`${prefix}Sales[Amount`, 'UNTERMINATED_STRUCTURED_REF');
        }
        expectParseError(String.raw`'C:\[Sales.xlsx]Q1:Q2'!Sales[Amount]`, 'INVALID_REFERENCE');
    });

    it('rejects malformed, ragged, nested, or non-constant array literals', () => {
        expectParseError('{}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{   }', 'INVALID_ARRAY_LITERAL');
        expectParseError('{1,}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{,1}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{1;2,3}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{1,2;3}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{{1}}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{A1}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{SUM(1)}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{1+2}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{--1}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{-TRUE}', 'INVALID_ARRAY_LITERAL');
        expectParseError('{1,2', 'INVALID_ARRAY_LITERAL');
    });

    it('enforces maxDepth on deeply nested expressions while allowing wide left-associative chains', () => {
        const deepParens = `${'('.repeat(10)}1${')'.repeat(10)}`;
        expect(parseFormula(deepParens, { maxDepth: 15 }).type).toBe('GroupExpr');
        expectParseError(deepParens, 'MAX_DEPTH_EXCEEDED', { maxDepth: 8 });

        const deepUnary = `${'-'.repeat(12)}1`;
        expectParseError(deepUnary, 'MAX_DEPTH_EXCEEDED', { maxDepth: 10 });

        // 平铺左结合链仅占用常量递归深度
        const wideChain = Array.from({ length: 400 }, () => '1').join('+');
        expect(parseFormula(wideChain, { maxDepth: 16 }).type).toBe('BinaryExpr');
    });

    it('validates ParseFormulaOptions bounds with RangeError', () => {
        expect(() => parseFormula('A1', { maxRow: 0 })).toThrow(RangeError);
        expect(() => parseFormula('A1', { maxCol: -1 })).toThrow(RangeError);
        expect(() => parseFormula('A1', { maxDepth: 1.5 })).toThrow(RangeError);
        expect(() => parseFormula('A1', { maxDepth: Number.NaN })).toThrow(RangeError);
    });
});
