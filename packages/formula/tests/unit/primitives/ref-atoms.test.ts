import { describe, expect, it } from 'vitest';

import {
    DEFAULT_MAX_COL,
    DEFAULT_MAX_ROW,
    formatCellAtom,
    formatColAtom,
    formatColLetters,
    formatRowAtom,
    parseCellAtom,
    parseColAtom,
    parseColIndex,
    parseRowAtom,
    parseRowNumber,
    shiftCellAtom,
    shiftColAtom,
    shiftRowAtom,
} from '../../../src/primitives/index.js';

describe('primitives/ref-atoms', () => {
    it('parses and formats column letters across Excel grid bounds and custom limits', () => {
        expect(parseColIndex('A')).toBe(1);
        expect(parseColIndex('z')).toBe(26);
        expect(parseColIndex('AA')).toBe(27);
        expect(parseColIndex('AZ')).toBe(52);
        expect(parseColIndex('BA')).toBe(53);
        expect(parseColIndex('ZZ')).toBe(702);
        expect(parseColIndex('AAA')).toBe(703);
        expect(parseColIndex('LOG')).toBe(8509);
        expect(parseColIndex('XFD')).toBe(DEFAULT_MAX_COL);
        expect(parseColIndex('xFd')).toBe(16_384);

        expect(parseColIndex('XFE')).toBeUndefined();
        expect(parseColIndex('AA', 26)).toBeUndefined();
        expect(parseColIndex('Z', 26)).toBe(26);
        expect(parseColIndex('')).toBeUndefined();
        expect(parseColIndex('A1')).toBeUndefined();
        expect(parseColIndex(' A')).toBeUndefined();
        expect(parseColIndex('列')).toBeUndefined();

        expect(formatColLetters(1)).toBe('A');
        expect(formatColLetters(26)).toBe('Z');
        expect(formatColLetters(27)).toBe('AA');
        expect(formatColLetters(52)).toBe('AZ');
        expect(formatColLetters(702)).toBe('ZZ');
        expect(formatColLetters(703)).toBe('AAA');
        expect(formatColLetters(16_384)).toBe('XFD');
        expect(() => formatColLetters(0)).toThrow(RangeError);
        expect(() => formatColLetters(-1)).toThrow(RangeError);
        expect(() => formatColLetters(1.5)).toThrow(RangeError);
        expect(() => formatColLetters(Number.NaN)).toThrow(RangeError);
        expect(() => formatColLetters(Number.POSITIVE_INFINITY)).toThrow(RangeError);
    });

    it('parses row numbers and rejects zero, leading zeros, signs, and out-of-range rows', () => {
        expect(parseRowNumber('1')).toBe(1);
        expect(parseRowNumber('1048576')).toBe(DEFAULT_MAX_ROW);
        expect(parseRowNumber('10', 10)).toBe(10);
        expect(parseRowNumber('11', 10)).toBeUndefined();
        expect(parseRowNumber('1048577')).toBeUndefined();
        expect(parseRowNumber('0')).toBeUndefined();
        expect(parseRowNumber('00')).toBeUndefined();
        expect(parseRowNumber('01')).toBeUndefined();
        expect(parseRowNumber('')).toBeUndefined();
        expect(parseRowNumber('-1')).toBeUndefined();
        expect(parseRowNumber('+1')).toBeUndefined();
        expect(parseRowNumber('1.0')).toBeUndefined();
        expect(parseRowNumber('1a')).toBeUndefined();
    });

    it('parses and formats A1 cell atoms with relative, mixed, and absolute anchors', () => {
        expect(parseCellAtom('a1')).toEqual({ col: 1, row: 1, colAbs: false, rowAbs: false });
        expect(parseCellAtom('$B2')).toEqual({ col: 2, row: 2, colAbs: true, rowAbs: false });
        expect(parseCellAtom('B$2')).toEqual({ col: 2, row: 2, colAbs: false, rowAbs: true });
        expect(parseCellAtom('$XFD$1048576')).toEqual({
            col: 16_384,
            row: 1_048_576,
            colAbs: true,
            rowAbs: true,
        });
        expect(parseCellAtom('B10', 10, 2)).toEqual({
            col: 2,
            row: 10,
            colAbs: false,
            rowAbs: false,
        });
        expect(parseCellAtom('C10', 10, 2)).toBeUndefined();
        expect(parseCellAtom('B11', 10, 2)).toBeUndefined();

        expect(parseCellAtom('XFE1')).toBeUndefined();
        expect(parseCellAtom('A1048577')).toBeUndefined();
        expect(parseCellAtom('A0')).toBeUndefined();
        expect(parseCellAtom('$A')).toBeUndefined();
        expect(parseCellAtom('$1')).toBeUndefined();
        expect(parseCellAtom('$$A1')).toBeUndefined();
        expect(parseCellAtom('A$$1')).toBeUndefined();
        expect(parseCellAtom('A$01')).toBeUndefined();
        expect(parseCellAtom('1A')).toBeUndefined();
        expect(parseCellAtom('A1B')).toBeUndefined();
        expect(parseCellAtom('A1 ')).toBeUndefined();

        expect(formatCellAtom({ col: 2, row: 3, colAbs: false, rowAbs: false })).toBe('B3');
        expect(formatCellAtom({ col: 2, row: 3, colAbs: true, rowAbs: false })).toBe('$B3');
        expect(formatCellAtom({ col: 2, row: 3, colAbs: false, rowAbs: true })).toBe('B$3');
        expect(formatCellAtom({ col: 16_384, row: 1_048_576, colAbs: true, rowAbs: true })).toBe(
            '$XFD$1048576',
        );
    });

    it('parses and formats row and column atoms with boundary checks', () => {
        expect(parseRowAtom('5')).toEqual({ row: 5, abs: false });
        expect(parseRowAtom('$1048576')).toEqual({ row: 1_048_576, abs: true });
        expect(parseRowAtom('$1048577')).toBeUndefined();
        expect(parseRowAtom('$')).toBeUndefined();
        expect(parseRowAtom('$0')).toBeUndefined();
        expect(parseRowAtom('')).toBeUndefined();
        expect(parseRowAtom('10', 9)).toBeUndefined();
        expect(formatRowAtom({ row: 5, abs: false })).toBe('5');
        expect(formatRowAtom({ row: 5, abs: true })).toBe('$5');

        expect(parseColAtom('ab')).toEqual({ col: 28, abs: false });
        expect(parseColAtom('$xfd')).toEqual({ col: 16_384, abs: true });
        expect(parseColAtom('$xfe')).toBeUndefined();
        expect(parseColAtom('$')).toBeUndefined();
        expect(parseColAtom('')).toBeUndefined();
        expect(parseColAtom('B', 1)).toBeUndefined();
        expect(formatColAtom({ col: 28, abs: false })).toBe('AB');
        expect(formatColAtom({ col: 28, abs: true })).toBe('$AB');
    });

    it('shifts atoms on exact grid boundaries, $ locks, and overflow/underflow', () => {
        expect(shiftCellAtom({ col: 1, row: 1, colAbs: false, rowAbs: false }, 0, 0)).toEqual({
            col: 1,
            row: 1,
            colAbs: false,
            rowAbs: false,
        });
        expect(shiftCellAtom({ col: 2, row: 2, colAbs: false, rowAbs: false }, -1, -1)).toEqual({
            col: 1,
            row: 1,
            colAbs: false,
            rowAbs: false,
        });
        expect(shiftCellAtom({ col: 1, row: 1, colAbs: true, rowAbs: false }, 0, -5)).toEqual({
            col: 1,
            row: 1,
            colAbs: true,
            rowAbs: false,
        });
        expect(
            shiftCellAtom({ col: 1, row: 1, colAbs: true, rowAbs: false }, -1, -5),
        ).toBeUndefined();
        expect(shiftCellAtom({ col: 1, row: 1, colAbs: false, rowAbs: true }, -5, 0)).toEqual({
            col: 1,
            row: 1,
            colAbs: false,
            rowAbs: true,
        });
        expect(
            shiftCellAtom({ col: 1, row: 1, colAbs: false, rowAbs: true }, -5, -1),
        ).toBeUndefined();
        expect(shiftCellAtom({ col: 1, row: 1, colAbs: true, rowAbs: true }, -10, -10)).toEqual({
            col: 1,
            row: 1,
            colAbs: true,
            rowAbs: true,
        });
        expect(
            shiftCellAtom({ col: 16_383, row: 1_048_575, colAbs: false, rowAbs: false }, 1, 1),
        ).toEqual({
            col: 16_384,
            row: 1_048_576,
            colAbs: false,
            rowAbs: false,
        });
        expect(
            shiftCellAtom({ col: 16_384, row: 1_048_576, colAbs: false, rowAbs: false }, 1, 0),
        ).toBeUndefined();
        expect(
            shiftCellAtom({ col: 16_384, row: 1_048_576, colAbs: false, rowAbs: false }, 0, 1),
        ).toBeUndefined();
        expect(
            shiftCellAtom({ col: 5, row: 5, colAbs: false, rowAbs: false }, 1, 0, 5, 5),
        ).toBeUndefined();

        expect(shiftRowAtom({ row: 2, abs: false }, -1)).toEqual({ row: 1, abs: false });
        expect(shiftRowAtom({ row: 1, abs: false }, -1)).toBeUndefined();
        expect(shiftRowAtom({ row: 1, abs: true }, -1)).toEqual({ row: 1, abs: true });
        expect(shiftRowAtom({ row: 1_048_576, abs: false }, 1)).toBeUndefined();

        expect(shiftColAtom({ col: 2, abs: false }, -1)).toEqual({ col: 1, abs: false });
        expect(shiftColAtom({ col: 1, abs: false }, -1)).toBeUndefined();
        expect(shiftColAtom({ col: 1, abs: true }, -1)).toEqual({ col: 1, abs: true });
        expect(shiftColAtom({ col: 16_384, abs: false }, 1)).toBeUndefined();
    });
});
