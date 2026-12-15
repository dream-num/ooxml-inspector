import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

const fixturesDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../fixtures');

function loadFixture(name: string): Uint8Array {
    return fs.readFileSync(path.join(fixturesDir, name));
}

describe('integration: real Mac Excel 16.115.3 fixtures', () => {
    it('reads workbook-sheets-excel.xlsx (sheet states, order, and chartsheet filtering)', () => {
        const wb = openWorkbook(loadFixture('workbook-sheets-excel.xlsx'));

        expect(wb.date1904).toBe(false);
        // ChartTab 为 chartsheet，不在 sheets() 中；剩余 3 张普通表保持 XML 顺序与状态
        expect(wb.sheets().map((s) => [s.name, s.sheetId, s.state])).toEqual([
            ['Summary', 1, 'visible'],
            ['HiddenSheet', 2, 'hidden'],
            ['VeryHiddenSheet', 3, 'veryHidden'],
        ]);

        const summary = wb.sheet('Summary');
        expect(summary?.cell('A1')?.value).toBe('Cat');
        expect(summary?.cell('B2')?.value).toBe(10);
    });

    it('reads shared-strings-excel.xlsx (dedup, whitespace preserve, multiline, and rich text)', () => {
        const wb = openWorkbook(loadFixture('shared-strings-excel.xlsx'));
        const sheet = wb.sheetAt(0);

        expect(wb.sharedStrings()).toEqual(['Hello', '  padded  ', 'line1\nline2', 'BoldNormal']);
        expect(sheet?.cell('A1')?.value).toBe('Hello');
        expect(sheet?.cell('A2')?.value).toBe('Hello');
        expect(sheet?.cell('A3')?.value).toBe('  padded  ');
        expect(sheet?.cell('A4')?.value).toBe('line1\nline2');
        expect(sheet?.cell('A5')?.value).toBe('BoldNormal');
    });

    it('reads cells-excel.xlsx (all scalar types, text vs error #DIV/0!, and styled empty cell)', () => {
        const wb = openWorkbook(loadFixture('cells-excel.xlsx'));
        const sheet = wb.sheetAt(0);

        expect(sheet?.cell('A1')).toMatchObject({ value: 42.5, valueType: 'number' });
        expect(sheet?.cell('B1')).toMatchObject({ value: true, valueType: 'boolean' });
        expect(sheet?.cell('C1')).toMatchObject({ value: false, valueType: 'boolean' });
        expect(sheet?.cell('D1')).toMatchObject({ value: 'Hello', valueType: 'string' });
        expect(sheet?.cell('E1')).toMatchObject({ value: '#DIV/0!', valueType: 'string' });
        expect(sheet?.cell('F1')).toMatchObject({ value: '#DIV/0!', valueType: 'error' });
        expect(sheet?.cell('G1')).toMatchObject({ value: '#N/A', valueType: 'error' });
        expect(sheet?.cell('H1')).toMatchObject({ value: null, valueType: 'empty', styleIndex: 2 });
    });

    it('reads formulas-excel.xlsx (normal, string/empty-string/bool caches, shared, and array formulas)', () => {
        const wb = openWorkbook(loadFixture('formulas-excel.xlsx'));
        const sheet = wb.sheetAt(0);

        expect(sheet?.cell('B1')).toMatchObject({ value: 100, valueType: 'number' });
        expect(sheet?.cell('B1')?.formula).toMatchObject({
            kind: 'normal',
            text: 'SUM(A1:A4)',
            hasCachedValue: true,
        });

        expect(sheet?.cell('B2')).toMatchObject({ value: 'OK', valueType: 'string' });
        expect(sheet?.cell('B2')?.formula?.hasCachedValue).toBe(true);

        expect(sheet?.cell('B3')).toMatchObject({ value: '', valueType: 'string' });
        expect(sheet?.cell('B3')?.formula?.hasCachedValue).toBe(true);

        expect(sheet?.cell('B4')).toMatchObject({ value: true, valueType: 'boolean' });

        expect(sheet?.cell('C1')?.formula).toMatchObject({
            kind: 'shared',
            text: 'A1*2',
            ref: 'C1:C4',
            sharedIndex: 0,
            hasCachedValue: true,
        });
        expect(sheet?.cell('C2')?.formula).toMatchObject({
            kind: 'shared',
            text: undefined,
            sharedIndex: 0,
            hasCachedValue: true,
        });
        expect(sheet?.cell('C2')?.value).toBe(40);
        expect(sheet?.cell('C4')?.value).toBe(80);

        expect(sheet?.cell('D1')?.formula).toMatchObject({
            kind: 'array',
            text: 'A1:A2+1',
            ref: 'D1:D2',
            hasCachedValue: true,
        });
        expect(sheet?.cell('D1')?.value).toBe(11);
        expect(sheet?.cell('D2')?.formula).toBeUndefined();
        expect(sheet?.cell('D2')?.value).toBe(21);
    });

    it('reads dimension-excel.xlsx (empty, single non-A1 cell, sparse, and styled/merged bounds)', () => {
        const wb = openWorkbook(loadFixture('dimension-excel.xlsx'));

        expect(wb.sheet('Empty')?.dimension).toMatchObject({
            ref: 'A1',
            startRow: 1,
            startCol: 1,
            endRow: 1,
            endCol: 1,
        });
        expect(wb.sheet('Empty')?.rows.size).toBe(0);

        expect(wb.sheet('SingleCell')?.dimension).toMatchObject({
            ref: 'C4',
            startRow: 4,
            startCol: 3,
            endRow: 4,
            endCol: 3,
        });
        expect(wb.sheet('SingleCell')?.cell('C4')?.value).toBe(42);

        expect(wb.sheet('Sparse')?.dimension).toMatchObject({
            ref: 'B2:E7',
            startRow: 2,
            startCol: 2,
            endRow: 7,
            endCol: 5,
        });

        const styledMerged = wb.sheet('StyledAndMerged');
        expect(styledMerged?.dimension).toMatchObject({
            ref: 'B2:F5',
            startRow: 2,
            startCol: 2,
            endRow: 5,
            endCol: 6,
        });
        expect(styledMerged?.mergeCells.map((m) => m.ref)).toEqual(['B2:D3']);
    });

    it('reads merge-cells-excel.xlsx (absent <mergeCells> and horizontal/vertical/block merges)', () => {
        const wb = openWorkbook(loadFixture('merge-cells-excel.xlsx'));

        const noMerge = wb.sheet('NoMerge');
        expect(noMerge?.mergeCells).toEqual([]);

        const merges = wb.sheet('Merges');
        expect(merges?.dimension?.ref).toBe('A1:E5');
        expect(merges?.mergeCells.map((m) => m.ref)).toEqual(['A1:C1', 'A3:A5', 'C3:E5']);
        expect(merges?.mergeCells[2]).toMatchObject({
            ref: 'C3:E5',
            startRow: 3,
            startCol: 3,
            endRow: 5,
            endCol: 5,
        });
        expect(merges?.cell('C3')?.value).toBe('Block');
        expect(merges?.cell('D4')).toMatchObject({ value: null, valueType: 'empty' });
    });

    it('reads cols-rows-excel.xlsx (sheetFormatPr, cols ranges, and row attributes incl. cell-less rows)', () => {
        const wb = openWorkbook(loadFixture('cols-rows-excel.xlsx'));

        const def = wb.sheet('DefaultSheet');
        expect(def?.sheetFormatPr).toMatchObject({
            baseColWidth: 10,
            defaultRowHeight: 16,
            outlineLevelRow: 0,
            outlineLevelCol: 0,
        });
        expect(def?.cols).toEqual([]);
        expect(def?.rows.size).toBe(0);

        const sheet = wb.sheet('ColsAndRows');
        expect(sheet?.sheetFormatPr).toMatchObject({
            baseColWidth: 10,
            defaultRowHeight: 16,
            outlineLevelRow: 1,
            outlineLevelCol: 1,
        });

        expect(sheet?.cols).toHaveLength(6);
        expect(sheet?.col(1)).toMatchObject({
            min: 1,
            max: 1,
            width: 25.83203125,
            customWidth: true,
        });
        // B:C 合并为单条 <col min="2" max="3">
        expect(sheet?.col(2)).toBe(sheet?.col(3));
        expect(sheet?.col(2)).toMatchObject({
            min: 2,
            max: 3,
            width: 18.83203125,
            customWidth: true,
        });
        expect(sheet?.col(4)).toMatchObject({ min: 4, max: 4, width: 0, hidden: true });
        expect(sheet?.col(5)).toMatchObject({ min: 5, max: 5, bestFit: true, customWidth: true });
        expect(sheet?.col(6)).toMatchObject({
            min: 6,
            max: 7,
            outlineLevel: 1,
            customWidth: false,
        });
        expect(sheet?.col(8)).toMatchObject({
            min: 8,
            max: 8,
            styleIndex: 1,
            customWidth: false,
        });
        expect(sheet?.col(99)).toBeUndefined();

        expect(Array.from(sheet?.rows.keys() ?? [])).toEqual([1, 2, 3, 4, 5, 6, 8]);
        expect(sheet?.row(1)).toMatchObject({ row: 1, height: undefined, customHeight: false });
        expect(sheet?.row(2)).toMatchObject({ row: 2, height: 32, customHeight: true });
        expect(sheet?.row(3)).toMatchObject({ row: 3, hidden: true });
        expect(sheet?.row(4)).toMatchObject({
            row: 4,
            styleIndex: 1,
            customFormat: true,
        });
        expect(sheet?.row(4)?.cells.size).toBe(0);
        expect(sheet?.row(5)).toMatchObject({ row: 5, outlineLevel: 1 });
        expect(sheet?.row(5)?.cells.size).toBe(0);
        expect(sheet?.row(8)).toMatchObject({
            row: 8,
            height: 40,
            customHeight: true,
        });
        expect(sheet?.row(8)?.cells.size).toBe(0);
        expect(sheet?.row(7)).toBeUndefined();
        expect(sheet?.cellAt(1, 5)?.value).toBe('AutoFittedLongHeaderText');

        const nonEmptyRefs: string[] = [];
        sheet?.forEachCell((c) => {
            nonEmptyRefs.push(c.ref);
        });
        expect(nonEmptyRefs).toEqual(['A1', 'E1', 'A2', 'A3']);
    });
});
