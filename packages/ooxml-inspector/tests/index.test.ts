import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, expectTypeOf, it } from 'vitest';

import { openWorkbook, xlsx } from '../src/index.js';
import type {
    FBorder,
    FBorderSide,
    FFill,
    FFont,
    FGradientFill,
    FGradientStop,
    FNamedStyle,
    FNumberFormat,
    FStyleColor,
} from '../src/xlsx.js';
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

    it('通过根入口、xlsx 命名空间和子路径查询工作簿样式', () => {
        const bytes = fs.readFileSync(
            new URL(
                '../../xlsx/tests/fixtures/excel-native/styles/named-style-local-overrides.xlsx',
                import.meta.url,
            ),
        );
        const named: xlsx.FNamedStyle | undefined = openWorkbook(bytes).namedStyle('Probe');
        const normal: FNamedStyle | undefined = openFromSubpath(bytes).normalStyle();
        const format: FNumberFormat | undefined = named?.numFmt;
        const base: xlsx.FNumberFormat | undefined = normal?.numFmt;
        expect(format?.formatCode).toBe('0.00');
        expect(base?.id).toBe(0);
        const font: FFont | undefined = named?.font;
        const color = font?.color;
        expectTypeOf(color).toEqualTypeOf<FStyleColor | undefined>();
        expectTypeOf<FStyleColor>().toEqualTypeOf<xlsx.FStyleColor>();
        expectTypeOf(named?.fill).toEqualTypeOf<FFill | undefined>();
        expectTypeOf(named?.border).toEqualTypeOf<FBorder | undefined>();
        expectTypeOf<xlsx.FFill['gradient']>().toEqualTypeOf<FGradientFill | undefined>();
        expectTypeOf<xlsx.FGradientFill['stops']>().toEqualTypeOf<readonly FGradientStop[]>();
        expectTypeOf<xlsx.FBorder['left']>().toEqualTypeOf<FBorderSide | undefined>();
        expect(named?.fill?.fgColor?.rgb).toBe('FFE699');
        expect(named?.border?.left?.hasLine).toBe(false);
        expect(font?.bold).toBe(true);
        expect(color?.partModel.theme).toBe(1);
        expect(color?.rgb).toBe('000000');
        expect(normal?.builtinId).toBe(0);
        expect(xlsx.openWorkbook(bytes).defaultStyle()?.namedStyle?.name).toBe(normal?.name);
    });
});
