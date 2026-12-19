import { describe, expect, it } from 'vitest';

import { tokenizeFormula } from '../../../src/lexer/index.js';
import type { FormulaToken, FormulaTokenType } from '../../../src/lexer/index.js';
import { ERROR_LITERALS, FormulaError } from '../../../src/primitives/index.js';
import type { FormulaErrorCode } from '../../../src/primitives/index.js';

function assertLossless(source: string): readonly FormulaToken[] {
    const tokens = tokenizeFormula(source);
    expect(tokens.map((t) => t.raw).join('')).toBe(source);
    let cursor = 0;
    for (const token of tokens) {
        expect(token.range.start).toBe(cursor);
        expect(token.range.end).toBe(cursor + token.raw.length);
        expect(source.slice(token.range.start, token.range.end)).toBe(token.raw);
        cursor = token.range.end;
    }
    expect(cursor).toBe(source.length);
    return tokens;
}

function typesAndRaws(tokens: readonly FormulaToken[]): [FormulaTokenType, string][] {
    return tokens.map((t) => [t.type, t.raw]);
}

function expectLexError(source: string, code: FormulaErrorCode, start: number, end: number): void {
    try {
        tokenizeFormula(source);
        throw new Error(`Expected FormulaError(${code}) for "${source}"`);
    } catch (err) {
        expect(err).toBeInstanceOf(FormulaError);
        const formulaErr = err as FormulaError;
        expect(formulaErr.code).toBe(code);
        expect(formulaErr.range).toEqual({ start, end });
    }
}

describe('lexer/tokenizer', () => {
    it('按 UTF-16 记录表前缀区间，保留相邻的字符串、数字与运算符', () => {
        const tokens = assertLossless('"x"&1+金额💰!A1');
        expect(typesAndRaws(tokens)).toEqual([
            ['string', '"x"'],
            ['operator', '&'],
            ['number', '1'],
            ['operator', '+'],
            ['sheetPrefix', '金额💰!'],
            ['ident', 'A1'],
        ]);
        expect(tokens[4]?.range).toEqual({ start: 6, end: 11 });
        expect(tokens[5]?.range).toEqual({ start: 11, end: 13 });
    });

    it('仅对带感叹号的完整表前缀扩展字符集', () => {
        expectLexError('1+💰', 'UNEXPECTED_CHAR', 2, 4);
        expectLexError('A—B', 'UNEXPECTED_CHAR', 1, 2);
        expectLexError('A—B:End_', 'UNEXPECTED_CHAR', 1, 2);
        expectLexError('[1]💰A[Col]', 'UNEXPECTED_CHAR', 3, 5);
        for (const ch of [
            '！',
            '，',
            '：',
            '（',
            '？',
            '、',
            '．',
            '＋',
            '\u3000',
            '\u00a0',
            '?',
        ]) {
            expectLexError(`A${ch}B!A1`, 'UNEXPECTED_CHAR', 1, 2);
        }
        expectLexError('A\\B!A1', 'INVALID_SHEET_PREFIX', 1, 4);
        expectLexError('１A!A1', 'UNEXPECTED_CHAR', 0, 1);
        for (const ch of '+-*/^&=<> #%@(),;{}') {
            expect(assertLossless(`A${ch}💰!A1`).map((t) => t.raw)).toEqual(['A', ch, '💰!', 'A1']);
        }
    });

    it('handles empty string and preserves exact whitespace losslessly', () => {
        expect(assertLossless('')).toEqual([]);
        expect(typesAndRaws(assertLossless('   \t\r\n '))).toEqual([['whitespace', '   \t\r\n ']]);
        expect(typesAndRaws(assertLossless('SUM( A1 : B1 )'))).toEqual([
            ['ident', 'SUM'],
            ['lparen', '('],
            ['whitespace', ' '],
            ['ident', 'A1'],
            ['whitespace', ' '],
            ['operator', ':'],
            ['whitespace', ' '],
            ['ident', 'B1'],
            ['whitespace', ' '],
            ['rparen', ')'],
        ]);
    });

    it('tokenizes all numeric forms, strings with escapes, and all 14 error literals', () => {
        expect(typesAndRaws(assertLossless('1e2+1.5E-1+.5+5.+1E+3'))).toEqual([
            ['number', '1e2'],
            ['operator', '+'],
            ['number', '1.5E-1'],
            ['operator', '+'],
            ['number', '.5'],
            ['operator', '+'],
            ['number', '5.'],
            ['operator', '+'],
            ['number', '1E+3'],
        ]);

        // 不完整科学计数法不吞掉 e
        expect(typesAndRaws(assertLossless('1e+A1'))).toEqual([
            ['number', '1'],
            ['ident', 'e'],
            ['operator', '+'],
            ['ident', 'A1'],
        ]);

        expect(typesAndRaws(assertLossless('"hello ""world"""&""'))).toEqual([
            ['string', '"hello ""world"""'],
            ['operator', '&'],
            ['string', '""'],
        ]);

        for (const literal of ERROR_LITERALS) {
            expect(typesAndRaws(assertLossless(literal))).toEqual([['error', literal]]);
            const lower = literal.toLowerCase();
            expect(typesAndRaws(assertLossless(lower))).toEqual([['error', lower]]);
        }

        // 非错误字面量的 `#` 扫为溢出运算符
        expect(typesAndRaws(assertLossless('C5#:D5'))).toEqual([
            ['ident', 'C5'],
            ['operator', '#'],
            ['operator', ':'],
            ['ident', 'D5'],
        ]);
    });

    it('tokenizes all operators, delimiters, leading "=", and dollarAtom variants', () => {
        expect(typesAndRaws(assertLossless('=A1<>B1<=C1>=D1<E1>F1'))).toEqual([
            ['operator', '='],
            ['ident', 'A1'],
            ['operator', '<>'],
            ['ident', 'B1'],
            ['operator', '<='],
            ['ident', 'C1'],
            ['operator', '>='],
            ['ident', 'D1'],
            ['operator', '<'],
            ['ident', 'E1'],
            ['operator', '>'],
            ['ident', 'F1'],
        ]);

        expect(typesAndRaws(assertLossless('{-1,+2;3,4}^2*3/4%-@A1'))).toEqual([
            ['lbrace', '{'],
            ['operator', '-'],
            ['number', '1'],
            ['comma', ','],
            ['operator', '+'],
            ['number', '2'],
            ['semicolon', ';'],
            ['number', '3'],
            ['comma', ','],
            ['number', '4'],
            ['rbrace', '}'],
            ['operator', '^'],
            ['number', '2'],
            ['operator', '*'],
            ['number', '3'],
            ['operator', '/'],
            ['number', '4'],
            ['operator', '%'],
            ['operator', '-'],
            ['operator', '@'],
            ['ident', 'A1'],
        ]);

        expect(typesAndRaws(assertLossless('$A$1:$B2+C$3+$D:$E+$1:$5+xFd$1048576'))).toEqual([
            ['dollarAtom', '$A$1'],
            ['operator', ':'],
            ['dollarAtom', '$B2'],
            ['operator', '+'],
            ['dollarAtom', 'C$3'],
            ['operator', '+'],
            ['dollarAtom', '$D'],
            ['operator', ':'],
            ['dollarAtom', '$E'],
            ['operator', '+'],
            ['dollarAtom', '$1'],
            ['operator', ':'],
            ['dollarAtom', '$5'],
            ['operator', '+'],
            ['dollarAtom', 'xFd$1048576'],
        ]);
    });

    it('disambiguates sheetPrefix, structuredRef, and ident across local, 3D, and external forms', () => {
        expect(typesAndRaws(assertLossless('Sheet1!A1:B2'))).toEqual([
            ['sheetPrefix', 'Sheet1!'],
            ['ident', 'A1'],
            ['operator', ':'],
            ['ident', 'B2'],
        ]);
        expect(typesAndRaws(assertLossless('Sheet1:Sheet3!A1'))).toEqual([
            ['sheetPrefix', 'Sheet1:Sheet3!'],
            ['ident', 'A1'],
        ]);
        expect(typesAndRaws(assertLossless("'Q1''s Data'!A1+'[1]Sheet 1:Sheet 3'!B2"))).toEqual([
            ['sheetPrefix', "'Q1''s Data'!"],
            ['ident', 'A1'],
            ['operator', '+'],
            ['sheetPrefix', "'[1]Sheet 1:Sheet 3'!"],
            ['ident', 'B2'],
        ]);
        expect(typesAndRaws(assertLossless('[1]!MyName+[1]Sheet1!A1+[1]Sheet1:Sheet3!B1'))).toEqual(
            [
                ['sheetPrefix', '[1]!'],
                ['ident', 'MyName'],
                ['operator', '+'],
                ['sheetPrefix', '[1]Sheet1!'],
                ['ident', 'A1'],
                ['operator', '+'],
                ['sheetPrefix', '[1]Sheet1:Sheet3!'],
                ['ident', 'B1'],
            ],
        );
        expect(
            typesAndRaws(
                assertLossless(
                    'SUM(Table1[[#Headers],[#Data],[Col1]:[Col2]],[1]Sales[Amount],[[#This Row],[Unit Price]],[#Data],[])',
                ),
            ),
        ).toEqual([
            ['ident', 'SUM'],
            ['lparen', '('],
            ['structuredRef', 'Table1[[#Headers],[#Data],[Col1]:[Col2]]'],
            ['comma', ','],
            ['structuredRef', '[1]Sales[Amount]'],
            ['comma', ','],
            ['structuredRef', '[[#This Row],[Unit Price]]'],
            ['comma', ','],
            ['structuredRef', '[#Data]'],
            ['comma', ','],
            ['structuredRef', '[]'],
            ['rparen', ')'],
        ]);

        // 链式冒号与双前缀范围不误判为 3D 表前缀
        expect(typesAndRaws(assertLossless('A1:B1:C1'))).toEqual([
            ['ident', 'A1'],
            ['operator', ':'],
            ['ident', 'B1'],
            ['operator', ':'],
            ['ident', 'C1'],
        ]);
        expect(typesAndRaws(assertLossless('Sheet2!A1:Sheet2!B2'))).toEqual([
            ['sheetPrefix', 'Sheet2!'],
            ['ident', 'A1'],
            ['operator', ':'],
            ['sheetPrefix', 'Sheet2!'],
            ['ident', 'B2'],
        ]);
        expect(typesAndRaws(assertLossless("SUM('Q1''s Data'!A1:Sheet2!B2)"))).toEqual([
            ['ident', 'SUM'],
            ['lparen', '('],
            ['sheetPrefix', "'Q1''s Data'!"],
            ['ident', 'A1'],
            ['operator', ':'],
            ['sheetPrefix', 'Sheet2!'],
            ['ident', 'B2'],
            ['rparen', ')'],
        ]);
        expect(typesAndRaws(assertLossless('[1]Sheet2!A1:[1]Sheet2!B2'))).toEqual([
            ['sheetPrefix', '[1]Sheet2!'],
            ['ident', 'A1'],
            ['operator', ':'],
            ['sheetPrefix', '[1]Sheet2!'],
            ['ident', 'B2'],
        ]);
        expect(typesAndRaws(assertLossless('Sheet2!A1:B2:Sheet2!C2'))).toEqual([
            ['sheetPrefix', 'Sheet2!'],
            ['ident', 'A1'],
            ['operator', ':'],
            ['ident', 'B2'],
            ['operator', ':'],
            ['sheetPrefix', 'Sheet2!'],
            ['ident', 'C2'],
        ]);
        expect(typesAndRaws(assertLossless('SUM(Sheet1:Sheet3!A1:B2)'))).toEqual([
            ['ident', 'SUM'],
            ['lparen', '('],
            ['sheetPrefix', 'Sheet1:Sheet3!'],
            ['ident', 'A1'],
            ['operator', ':'],
            ['ident', 'B2'],
            ['rparen', ')'],
        ]);

        // `\` 开头标识符与外部工作簿 `\` 开头表名
        expect(typesAndRaws(assertLossless('\\MyName+[1]\\Sales[Amount]'))).toEqual([
            ['ident', '\\MyName'],
            ['operator', '+'],
            ['structuredRef', '[1]\\Sales[Amount]'],
        ]);

        // _xlfn 前缀与高阶调用
        expect(typesAndRaws(assertLossless('_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(5)'))).toEqual([
            ['ident', '_xlfn.LAMBDA'],
            ['lparen', '('],
            ['ident', '_xlpm.x'],
            ['comma', ','],
            ['ident', '_xlpm.x'],
            ['operator', '+'],
            ['number', '1'],
            ['rparen', ')'],
            ['lparen', '('],
            ['number', '5'],
            ['rparen', ')'],
        ]);
    });

    it('reports accurate FormulaError codes and TextRanges on invalid lexical inputs', () => {
        expectLexError('A1+"unterminated', 'UNTERMINATED_STRING', 3, 16);
        expectLexError("A1+'unterminated", 'UNTERMINATED_SHEET_PREFIX', 3, 16);
        expectLexError("'Sheet 1'A1", 'INVALID_SHEET_PREFIX', 0, 9);
        expectLexError("''!A1", 'INVALID_SHEET_PREFIX', 0, 3);
        expectLexError('[]!A1', 'INVALID_SHEET_PREFIX', 0, 3);
        expectLexError('Table1[Col', 'UNTERMINATED_STRUCTURED_REF', 0, 10);
        expectLexError('[1]Sales[Col', 'UNTERMINATED_STRUCTURED_REF', 0, 12);
        expectLexError('[#Data', 'UNTERMINATED_STRUCTURED_REF', 0, 6);
        expectLexError('Table1[#Unknown]', 'INVALID_STRUCTURED_REF', 0, 16);
        expectLexError('Table1[[#Data],[#Headers]]', 'INVALID_STRUCTURED_REF', 0, 26);
        expectLexError('SUM(Table1[@[Unit Price]])', 'INVALID_STRUCTURED_REF', 4, 25);
        expectLexError('SUM([@[Unit Price]])', 'INVALID_STRUCTURED_REF', 4, 19);
        expectLexError('SUM(Table1[Item #1])', 'INVALID_STRUCTURED_REF', 4, 19);
        expectLexError('A1+~B1', 'UNEXPECTED_CHAR', 3, 4);
        expectLexError('A1+$', 'UNEXPECTED_CHAR', 3, 4);
        expectLexError('A1+.B1', 'UNEXPECTED_CHAR', 3, 4);
        expectLexError('!A1', 'UNEXPECTED_CHAR', 0, 1);
    });
});
