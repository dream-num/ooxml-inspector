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

    it('区分盘符与三维范围的冒号，解码路径和表名内的单引号', () => {
        for (const extension of ['xls', 'xlsx', 'xlsm', 'xlsb']) {
            const workbook = String.raw`C:\Sales.${extension}`;
            expect(parseSheetPrefix(`'${workbook}'!`)).toEqual({
                workbook,
                sheet: undefined,
                endSheet: undefined,
                quoted: true,
            });
        }
        expect(parseSheetPrefix(String.raw`'d:\Q1''s\[销售.XLSX]O''Brien:Q2'!`)).toEqual({
            workbook: String.raw`d:\Q1's\销售.XLSX`,
            sheet: "O'Brien",
            endSheet: 'Q2',
            quoted: true,
        });
        expect(parseSheetPrefix("'A:B'!")).toMatchObject({
            workbook: undefined,
            sheet: 'A',
            endSheet: 'B',
        });
    });

    it('拒绝缺少引号、非法路径及畸形的工作簿或工作表名', () => {
        for (const raw of [
            String.raw`C:\Sales.xlsx!`,
            String.raw`'dir\Sales.xlsx'!`,
            String.raw`'\\server\share\Sales.xlsx'!`,
            "'https://example.com/Sales.xlsx'!",
            String.raw`'1:\Sales.xlsx'!`,
            String.raw`'C:\dir\'!`,
            String.raw`'C:\dir\\Sales.xlsx'!`,
            String.raw`'C:\dir\Sales.txt'!`,
            String.raw`'C:\dir\.xlsx'!`,
            "'C:\\dir\\Bad\tName.xlsx'!",
            String.raw`'C:\dir:sub\Sales.xlsx'!`,
            String.raw`'C:\dir\Bad?.xlsx'!`,
            String.raw`'C:\dir\Sales.xlsx:Data'!`,
            String.raw`'C:\dir\[]Data'!`,
            String.raw`'C:\dir\[Sales.xlsx'!`,
            String.raw`'C:\dir\[Sales.xlsx]'!`,
            String.raw`'C:\dir\[Sales.xlsx]A/B'!`,
            String.raw`'C:\dir\[Sales.xlsx]A:B:C'!`,
        ]) {
            expectSheetPrefixError(raw, 4);
        }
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
