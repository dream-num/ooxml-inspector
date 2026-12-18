import { describe, expect, it } from 'vitest';

import { parseSheetPrefix } from '../../../src/lexer/index.js';
import { FormulaError } from '../../../src/primitives/index.js';

function expectSheetPrefixError(raw: string, baseOffset = 0): FormulaError {
    try {
        parseSheetPrefix(raw, baseOffset);
        throw new Error(`Expected FormulaError for "${raw}"`);
    } catch (err) {
        expect(err).toBeInstanceOf(FormulaError);
        const formulaErr = err as FormulaError;
        expect(formulaErr.code).toBe('INVALID_SHEET_PREFIX');
        expect(formulaErr.range).toEqual({ start: baseOffset, end: baseOffset + raw.length });
        return formulaErr;
    }
}

describe('lexer/sheet-prefix', () => {
    it('parses unquoted single-sheet, 3D, and external workbook prefixes', () => {
        expect(parseSheetPrefix('Sheet1!')).toEqual({
            workbook: undefined,
            sheet: 'Sheet1',
            endSheet: undefined,
            quoted: false,
        });
        expect(parseSheetPrefix('Q1.Data_2!')).toEqual({
            workbook: undefined,
            sheet: 'Q1.Data_2',
            endSheet: undefined,
            quoted: false,
        });
        expect(parseSheetPrefix('数据表!')).toEqual({
            workbook: undefined,
            sheet: '数据表',
            endSheet: undefined,
            quoted: false,
        });
        expect(parseSheetPrefix('Sheet1:Sheet3!')).toEqual({
            workbook: undefined,
            sheet: 'Sheet1',
            endSheet: 'Sheet3',
            quoted: false,
        });
        expect(parseSheetPrefix('[1]Sheet1!')).toEqual({
            workbook: '1',
            sheet: 'Sheet1',
            endSheet: undefined,
            quoted: false,
        });
        expect(parseSheetPrefix('[1]Sheet1:Sheet3!')).toEqual({
            workbook: '1',
            sheet: 'Sheet1',
            endSheet: 'Sheet3',
            quoted: false,
        });
        expect(parseSheetPrefix('[1]!')).toEqual({
            workbook: '1',
            sheet: undefined,
            endSheet: undefined,
            quoted: false,
        });
    });

    it('parses quoted prefixes, decodes doubled quotes, and handles 3D/external workbooks', () => {
        expect(parseSheetPrefix("'Sheet 1'!")).toEqual({
            workbook: undefined,
            sheet: 'Sheet 1',
            endSheet: undefined,
            quoted: true,
        });
        expect(parseSheetPrefix("'Q1''s Data'!")).toEqual({
            workbook: undefined,
            sheet: "Q1's Data",
            endSheet: undefined,
            quoted: true,
        });
        expect(parseSheetPrefix("'Sheet 1:Sheet 3'!")).toEqual({
            workbook: undefined,
            sheet: 'Sheet 1',
            endSheet: 'Sheet 3',
            quoted: true,
        });
        expect(parseSheetPrefix("'[1]Sheet 1'!")).toEqual({
            workbook: '1',
            sheet: 'Sheet 1',
            endSheet: undefined,
            quoted: true,
        });
        expect(parseSheetPrefix("'[1]Sheet 1:Sheet 3'!")).toEqual({
            workbook: '1',
            sheet: 'Sheet 1',
            endSheet: 'Sheet 3',
            quoted: true,
        });
        expect(parseSheetPrefix("'[Book 1.xlsx]Q1''s:Q2''s'!")).toEqual({
            workbook: 'Book 1.xlsx',
            sheet: "Q1's",
            endSheet: "Q2's",
            quoted: true,
        });
        expect(parseSheetPrefix("'[1]'!")).toEqual({
            workbook: '1',
            sheet: undefined,
            endSheet: undefined,
            quoted: true,
        });
    });

    it('rejects malformed sheet prefixes with INVALID_SHEET_PREFIX and exact TextRange', () => {
        expectSheetPrefixError('');
        expectSheetPrefixError('!');
        expectSheetPrefixError('Sheet1');
        expectSheetPrefixError("''!", 4);
        expectSheetPrefixError("'Sheet1!", 2);
        expectSheetPrefixError("'Q1's Data'!");
        expectSheetPrefixError("Sheet'1!");
        expectSheetPrefixError('[]!');
        expectSheetPrefixError('[]Sheet1!');
        expectSheetPrefixError('[1Sheet1!');
        expectSheetPrefixError('[[1]]Sheet1!');
        expectSheetPrefixError(':Sheet2!');
        expectSheetPrefixError('Sheet1:!');
        expectSheetPrefixError('Sheet1:Sheet2:Sheet3!');
        expectSheetPrefixError("'A/B'!");
        expectSheetPrefixError("'A\\B'!");
        expectSheetPrefixError("'A*B'!");
        expectSheetPrefixError("'A?B'!");
        expectSheetPrefixError("'A[B'!");
        expectSheetPrefixError("'A]B'!");
    });
});
