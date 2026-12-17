import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { openWorkbook } from '../../src/index.js';

function fixture(name: string) {
    return readFileSync(new URL(`../fixtures/excel-native/styles/${name}.xlsx`, import.meta.url));
}

describe('填充和边框查询', () => {
    it('纯色和双色图案分别保留颜色节点与可解析的 RGB', () => {
        const ws = openWorkbook(fixture('fills')).worksheetAt(0);
        const solid = ws?.cell('A1').style()?.fill;
        expect(solid?.patternType).toBe('solid');
        expect(solid?.fgColor?.rgb).toBe('FFFF00');
        expect(solid?.fgColor?.partModel).toBe(solid?.partModel.patternFill?.fgColor);
        expect(solid?.bgColor?.partModel.indexed).toBe(64);
        expect(solid?.bgColor?.rgb).toBeUndefined();
        expect(solid?.gradient).toBeUndefined();
        const pattern = ws?.cell('A2').style()?.fill;
        expect(pattern?.patternType).toBe('gray125');
        expect(pattern?.fgColor?.rgb).toBe('0000FF');
        expect(pattern?.bgColor?.rgb).toBe('FFFFC8');
        expect(ws?.cell('A3').style()?.fill?.bgColor).toBeUndefined();
    });

    it('线性渐变的主题色标只在访问 rgb 时加载主题', () => {
        const files = unzipSync(fixture('fills'));
        const xml = files['xl/styles.xml'];
        if (!xml) throw new Error('Missing styles');
        files['xl/styles.xml'] = strToU8(
            strFromU8(xml).replace(
                '<patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill>',
                `<gradientFill type="linear" degree="45">
                <stop position="0"><color rgb="FFFF0000"/></stop>
                <stop position="1"><color theme="4" tint="0.4"/></stop>
            </gradientFill>`,
            ),
        );
        const load = () =>
            openWorkbook(zipSync(files)).worksheetAt(0)?.cell('A1').style()?.fill?.gradient;
        const gradient = load();
        expect(gradient?.type).toBe('linear');
        expect(gradient?.degree).toBe(45);
        expect(gradient?.stops.map((stop) => stop.color.rgb)).toEqual(['FF0000', '46B1E1']);
        files['xl/theme/theme1.xml'] = strToU8('<wrong/>');
        const stops = load()?.stops;
        expect(stops?.[0]?.color.rgb).toBe('FF0000');
        expect(stops?.[1]?.color.partModel.theme).toBe(4);
        expect(() => stops?.[1]?.color.rgb).toThrowError(
            expect.objectContaining({ code: 'INVALID_THEME' }),
        );
    });

    it('四边和对角线独立查询，线型与颜色能否解析互不影响', () => {
        const ws = openWorkbook(fixture('borders')).worksheetAt(0);
        const border = ws?.cell('B2').style()?.border;
        expect(border?.left?.style).toBe('mediumDashed');
        expect(border?.top?.style).toBe('thin');
        expect(border?.right?.color?.rgb).toBe('FF0000');
        expect(border?.bottom).toMatchObject({ style: 'double', hasLine: true });
        expect(border?.bottom?.color?.partModel.indexed).toBe(64);
        expect(border?.bottom?.color?.rgb).toBeUndefined();
        expect(border?.diagonal?.hasLine).toBe(false);
        const up = ws?.cell('D2').style()?.border;
        expect(up?.diagonalUp).toBe(true);
        expect(up?.diagonalDown).toBeUndefined();
        expect(up?.diagonal?.color?.rgb).toBe('0000FF');
        const both = ws?.cell('H2').style()?.border;
        expect(both).toMatchObject({
            diagonalUp: true,
            diagonalDown: true,
            diagonal: { hasLine: true, style: 'thin' },
        });
    });
});
