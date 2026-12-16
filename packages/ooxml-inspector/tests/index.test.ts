import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';

import { openWorkbook, xlsx } from '../src/index.js';
import { FCol, FWorkbook, openWorkbook as openFromSubpath } from '../src/xlsx.js';

const fixturePath = path.resolve(
    path.dirname(fileURLToPath(import.meta.url)),
    '../../xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx',
);

describe('ooxml-inspector aggregate entry', () => {
    it('re-exports xlsx via root entry, xlsx namespace, and ./xlsx subpath', () => {
        const bytes = fs.readFileSync(fixturePath);

        const wb1 = openWorkbook(bytes);
        const wb2 = xlsx.openWorkbook(bytes);
        const wb3 = openFromSubpath(bytes);

        expect(wb1).toBeInstanceOf(FWorkbook);
        expect(wb2).toBeInstanceOf(xlsx.FWorkbook);
        expect(wb3).toBeInstanceOf(FWorkbook);
        expect(wb1.worksheetAt(0)?.cell('A1').value).toBe(42.5);
        expect(wb2.worksheetAt(0)?.cell('D1').value).toBe('Hello');
        expect(wb1.worksheetAt(0)?.row(1)).toBeInstanceOf(xlsx.FRow);
        expect(wb2.worksheetAt(0)?.col('A')).toBeInstanceOf(FCol);
        const f1 = wb3.worksheetAt(0)?.cell('F1');
        expect(f1?.value).toBe('#DIV/0!');
        expect(f1?.valueType).toBe('error');
    });
});
