import { describe, expect, it } from 'vitest';

import { FormulaError as PublicFormulaError } from '../../../src/index.js';
import {
    BP,
    ERROR_LITERALS,
    FormulaError,
    isErrorLiteral,
    isFormulaWhitespaceCode,
    isNamePartChar,
    isNameStartChar,
    matchErrorLiteral,
} from '../../../src/primitives/index.js';

describe('primitives/constants and errors', () => {
    it('recognizes all 8 classic and 6 modern error literals case-insensitively with boundaries', () => {
        expect(ERROR_LITERALS).toHaveLength(14);
        for (const lit of ERROR_LITERALS) {
            expect(isErrorLiteral(lit)).toBe(true);
            expect(isErrorLiteral(lit.toLowerCase())).toBe(true);
            expect(matchErrorLiteral(lit, 0)).toBe(lit.length);
            expect(matchErrorLiteral(lit.toLowerCase(), 0)).toBe(lit.length);
            expect(matchErrorLiteral(`SUM(${lit})`, 4)).toBe(4 + lit.length);
        }

        // #N/A 与 #GETTING_DATA 后接名称字符（含非 BMP Unicode 字母）时不应误匹配
        expect(matchErrorLiteral('#N/Afoo', 0)).toBe(-1);
        expect(matchErrorLiteral('#N/A_1', 0)).toBe(-1);
        expect(matchErrorLiteral('#N/A.x', 0)).toBe(-1);
        expect(matchErrorLiteral('#N/A𐐀', 0)).toBe(-1);
        expect(matchErrorLiteral('#GETTING_DATA1', 0)).toBe(-1);
        expect(matchErrorLiteral('#GETTING_DATA𐐀', 0)).toBe(-1);
        expect(matchErrorLiteral('#GETTING_DATA)', 0)).toBe(13);

        // 后接运算符或分隔符时应精确匹配
        expect(matchErrorLiteral('#N/A+1', 0)).toBe(4);
        expect(matchErrorLiteral('#REF!#', 0)).toBe(5);
        expect(matchErrorLiteral('A1', 0)).toBe(-1);
        expect(matchErrorLiteral('#UNKNOWN', 0)).toBe(-1);
    });

    it('classifies whitespace and identifier characters including Unicode', () => {
        expect(isFormulaWhitespaceCode(0x20)).toBe(true);
        expect(isFormulaWhitespaceCode(0x09)).toBe(true);
        expect(isFormulaWhitespaceCode(0x0a)).toBe(true);
        expect(isFormulaWhitespaceCode(0x0d)).toBe(true);
        expect(isFormulaWhitespaceCode(0x21)).toBe(false);

        expect(isNameStartChar('A')).toBe(true);
        expect(isNameStartChar('z')).toBe(true);
        expect(isNameStartChar('_')).toBe(true);
        expect(isNameStartChar('\\')).toBe(true);
        expect(isNameStartChar('销')).toBe(true);
        expect(isNameStartChar('é')).toBe(true);
        expect(isNameStartChar('1')).toBe(false);
        expect(isNameStartChar('.')).toBe(false);
        expect(isNameStartChar('$')).toBe(false);
        expect(isNameStartChar('@')).toBe(false);

        expect(isNamePartChar('0')).toBe(true);
        expect(isNamePartChar('9')).toBe(true);
        expect(isNamePartChar('.')).toBe(true);
        expect(isNamePartChar('_')).toBe(true);
        expect(isNamePartChar('额')).toBe(true);
        expect(isNamePartChar('-')).toBe(false);
        expect(isNamePartChar(' ')).toBe(false);
        expect(isNamePartChar('!')).toBe(false);
    });

    it('preserves strict Pratt precedence ordering invariants', () => {
        expect(BP.COMPARE).toBeLessThan(BP.CONCAT);
        expect(BP.CONCAT).toBeLessThan(BP.ADD);
        expect(BP.ADD).toBeLessThan(BP.MUL);
        expect(BP.MUL).toBeLessThan(BP.POWER);
        expect(BP.POWER).toBeLessThan(BP.UNARY);
        expect(BP.UNARY).toBeLessThan(BP.PERCENT);
        expect(BP.PERCENT).toBeLessThan(BP.UNION);
        expect(BP.UNION).toBeLessThan(BP.IMPLICIT_INTERSECT);
        expect(BP.IMPLICIT_INTERSECT).toBeLessThan(BP.INTERSECT);
        expect(BP.INTERSECT).toBeLessThan(BP.RANGE);
        expect(BP.RANGE).toBeLessThan(BP.POSTFIX_CALL_SPILL);
    });

    it('constructs and re-exports typed FormulaError with code and UTF-16 range', () => {
        expect(PublicFormulaError).toBe(FormulaError);
        const err = new FormulaError('UNEXPECTED_CHAR', 'Unexpected char', { start: 3, end: 4 });
        expect(err).toBeInstanceOf(Error);
        expect(err).toBeInstanceOf(FormulaError);
        expect(err.name).toBe('FormulaError');
        expect(err.code).toBe('UNEXPECTED_CHAR');
        expect(err.message).toBe('Unexpected char');
        expect(err.range).toEqual({ start: 3, end: 4 });
    });
});
