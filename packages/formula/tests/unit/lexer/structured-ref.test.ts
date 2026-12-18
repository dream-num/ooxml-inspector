import { describe, expect, it } from 'vitest';

import { parseStructuredRef, scanBalancedBrackets } from '../../../src/lexer/index.js';
import { FormulaError } from '../../../src/primitives/index.js';
import type { FormulaErrorCode } from '../../../src/primitives/index.js';

function expectStructuredRefError(
    raw: string,
    expectedCode: FormulaErrorCode = 'INVALID_STRUCTURED_REF',
    baseOffset = 0,
): FormulaError {
    try {
        parseStructuredRef(raw, baseOffset);
        throw new Error(`Expected FormulaError(${expectedCode}) for "${raw}"`);
    } catch (err) {
        expect(err).toBeInstanceOf(FormulaError);
        const formulaErr = err as FormulaError;
        expect(formulaErr.code).toBe(expectedCode);
        expect(formulaErr.range).toEqual({ start: baseOffset, end: baseOffset + raw.length });
        return formulaErr;
    }
}

describe('lexer/structured-ref', () => {
    it('scans balanced brackets while skipping single-quote escapes', () => {
        expect(scanBalancedBrackets('[Amount]+1', 0)).toBe(8);
        expect(scanBalancedBrackets('[[#Headers],[Col1]:[Col2]]+1', 0)).toBe(26);
        expect(scanBalancedBrackets("[Price '[USD']]+1", 0)).toBe(15);
        expect(scanBalancedBrackets("[Col'']]+1", 0)).toBe(7);
        expect(scanBalancedBrackets('[unclosed', 0)).toBe(-1);
        expect(scanBalancedBrackets("[escaped']", 0)).toBe(-1);
        expect(scanBalancedBrackets('no-bracket', 0)).toBe(-1);
    });

    it('parses local, table-omitted, empty, and external workbook structured references', () => {
        expect(parseStructuredRef('Table1[Amount]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Amount',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[Unit Price]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Unit Price',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('[]')).toEqual({
            workbook: undefined,
            table: undefined,
            items: [],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('[Amount]')).toEqual({
            workbook: undefined,
            table: undefined,
            items: [],
            startColumn: 'Amount',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[Amount]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Amount',
            endColumn: undefined,
        });
        expect(parseStructuredRef('[1]Sales[Amount]')).toEqual({
            workbook: '1',
            table: 'Sales',
            items: [],
            startColumn: 'Amount',
            endColumn: undefined,
        });
        expect(parseStructuredRef('[1]Sales[[#Headers],[#Data],[Col1]:[Col2]]')).toEqual({
            workbook: '1',
            table: 'Sales',
            items: ['Headers', 'Data'],
            startColumn: 'Col1',
            endColumn: 'Col2',
        });
        expect(parseStructuredRef('销售表[金额]')).toEqual({
            workbook: undefined,
            table: '销售表',
            items: [],
            startColumn: '金额',
            endColumn: undefined,
        });
    });

    it('parses all five special item specifiers, valid combinations, and column ranges', () => {
        expect(parseStructuredRef('Table1[#All]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['All'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[#data]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['Data'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('[#Headers]')).toEqual({
            workbook: undefined,
            table: undefined,
            items: ['Headers'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('[#TOTALS]')).toEqual({
            workbook: undefined,
            table: undefined,
            items: ['Totals'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[#this row]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['This Row'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[#Data]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['Data'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[#Headers],[#Data]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['Headers', 'Data'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[#Data], [#Totals]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['Data', 'Totals'],
            startColumn: undefined,
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[Col1]:[Col2]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Col1',
            endColumn: 'Col2',
        });
        expect(parseStructuredRef('Table1[[#This Row],[Amount]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['This Row'],
            startColumn: 'Amount',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[#Headers],[#Data],[Col1] : [Col2]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['Headers', 'Data'],
            startColumn: 'Col1',
            endColumn: 'Col2',
        });
        // 单个方括号内的冒号是普通列名字符，不视为列范围
        expect(parseStructuredRef('Table1[Ratio 1:2]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Ratio 1:2',
            endColumn: undefined,
        });
    });

    it('treats "@" as a literal column character in OOXML XML and decodes single-quote escapes', () => {
        expect(parseStructuredRef("Table1[Price '[USD']]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Price [USD]',
            endColumn: undefined,
        });
        expect(parseStructuredRef("Table1['#Count]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: '#Count',
            endColumn: undefined,
        });
        expect(parseStructuredRef("Table1[Item '#1]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Item #1',
            endColumn: undefined,
        });
        expect(parseStructuredRef("Table1[Q1''s]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: "Q1's",
            endColumn: undefined,
        });
        // Excel 16.115.3 XML 存储态中 `@` 为普通列名字符（且打开期兼容 `'@` 并写出为 `@`）
        expect(parseStructuredRef('Table1[@Rate]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: '@Rate',
            endColumn: undefined,
        });
        expect(parseStructuredRef("Table1['@Rate]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: '@Rate',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[@]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: '@',
            endColumn: undefined,
        });
        expect(parseStructuredRef("Table1['@]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: '@',
            endColumn: undefined,
        });
        expect(parseStructuredRef('[@Rate]')).toEqual({
            workbook: undefined,
            table: undefined,
            items: [],
            startColumn: '@Rate',
            endColumn: undefined,
        });
        expect(parseStructuredRef('[@]')).toEqual({
            workbook: undefined,
            table: undefined,
            items: [],
            startColumn: '@',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[@Rate]:[@]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: '@Rate',
            endColumn: '@',
        });
        expect(parseStructuredRef('Table1[[#This Row],[@Rate]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['This Row'],
            startColumn: '@Rate',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[Amount(+@)]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'Amount(+@)',
            endColumn: undefined,
        });
        expect(parseStructuredRef("Table1[A']@B]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: [],
            startColumn: 'A]@B',
            endColumn: undefined,
        });
        expect(parseStructuredRef('Table1[[#Data],[Amount(+@)]]')).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['Data'],
            startColumn: 'Amount(+@)',
            endColumn: undefined,
        });
        expect(parseStructuredRef("Table1[[#This Row],['#A]:['@B]]")).toEqual({
            workbook: undefined,
            table: 'Table1',
            items: ['This Row'],
            startColumn: '#A',
            endColumn: '@B',
        });
    });

    it('rejects invalid item combinations, malformed brackets, UI-only "@[...]", bad escapes, and unclosed refs', () => {
        expectStructuredRefError('Table1[#Unknown]', 'INVALID_STRUCTURED_REF', 5);
        expectStructuredRefError('Table1[[#Data],[#Headers]]');
        expectStructuredRefError('Table1[[#All],[#Data]]');
        expectStructuredRefError('Table1[[#Headers],[#Totals]]');
        expectStructuredRefError('Table1[[#This Row],[#Data]]');
        expectStructuredRefError('Table1[[#Headers],[#Data],[#Totals]]');
        expectStructuredRefError('Table1[[Col1],[Col2]]');
        expectStructuredRefError('Table1[[Col1]:[Col2]:[Col3]]');
        expectStructuredRefError('Table1[[#Headers]:[Col1]]');
        expectStructuredRefError('Table1[[#Headers],]');
        expectStructuredRefError('Table1[[]]');
        expectStructuredRefError('Table1[   ]');
        // UI 态 `@[Unit Price]` 含未转义 `[`，经 Excel 16.115.3 实测触发修复弹窗，非合法 OOXML XML 结构化引用
        expectStructuredRefError('Table1[@[Unit Price]]');
        expectStructuredRefError('[@[Unit Price]]');
        expectStructuredRefError('Table1[@[Amount]]');
        expectStructuredRefError('Table1[@[Col1]:[Col2]]');
        expectStructuredRefError('Table1[@[#Data]]');
        expectStructuredRefError("Table1[Bad'Escape]");
        expectStructuredRefError('Table1[Bad#Char]');
        expectStructuredRefError('Table1[Item #1]');
        expectStructuredRefError('[]Sales[Amount]');
        expectStructuredRefError('[1]123[Amount]');
        expectStructuredRefError('Table1[Col]extra');
        expectStructuredRefError('Table1[Unclosed', 'UNTERMINATED_STRUCTURED_REF', 3);
        expectStructuredRefError('[Unclosed', 'UNTERMINATED_STRUCTURED_REF', 0);
    });
});
