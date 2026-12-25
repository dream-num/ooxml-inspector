import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

function load(source: 'synthetic' | 'excel-resaved', name: string) {
    const path = new URL(`../fixtures/${source}/styles/${name}.xlsx`, import.meta.url);
    const wb = openWorkbook(readFileSync(path));
    const ws = wb.worksheet('Style');
    if (!ws) throw new Error(name);
    return { wb, style: (row: number) => ws.cell(`A${row}`).style() };
}

describe('工作簿默认主题与包内主题', () => {
    it('原始主题与默认版本可以冲突，颜色和字体保留声明', () => {
        const { wb, style } = load('synthetic', 'theme-version');
        expect(wb.parts.workbook.workbookPr?.defaultThemeVersion).toBe(202300);
        expect(wb.parts.theme()?.themeElements.clrScheme.accent1).toMatchObject({ val: '8030A0' });
        for (let i = 0; i < 12; i++) expect(style(i + 1)?.font?.color?.partModel.theme).toBe(i);
        expect(
            Array.from({ length: 9 }, (_, i) => style(i + 13)?.font?.color?.partModel.tint),
        ).toEqual([-1, -0.5, -0.25, 0.2, 0.4, 0.5, 0.6, 0.8, 1]);
        expect(style(25)?.font?.color?.partModel.auto).toBe(true);
        expect(style(26)?.font?.color?.partModel.rgb).toBe('00123456');
        expect(style(27)?.font?.color?.partModel.rgb).toBe('FF123456');
        expect(style(28)?.font?.color?.partModel).toMatchObject({ rgb: 'FF156082', tint: 0.4 });
        expect([30, 31, 32, 33].map((i) => style(i)?.font?.scheme)).toEqual([
            'major',
            'minor',
            'none',
            undefined,
        ]);
        expect(style(30)?.font?.name).toBe('Courier New');
    });

    it.each([
        ['theme-version-0', undefined, '8030A0', '宋体', '黑体'],
        ['theme-version-124226', 124226, '4F81BD', '宋体', '宋体'],
        ['theme-version-153223', 153223, '4472C4', '宋体', '宋体'],
        ['theme-version-166925', 166925, '4472C4', '等线 Light', '等线'],
        ['theme-version', 202300, '156082', '等线 Light', '等线'],
    ] as const)('%s 的 Excel 重存主题与单元格引用', (name, version, accent, major, minor) => {
        const { wb, style } = load('excel-resaved', name);
        expect(wb.parts.workbook.workbookPr?.defaultThemeVersion).toBe(version);
        const theme = wb.parts.theme()?.themeElements;
        expect(theme?.clrScheme.accent1).toMatchObject({ type: 'srgbClr', val: accent });
        expect(theme?.fontScheme.majorFont.fonts.find((f) => f.script === 'Hans')?.typeface).toBe(
            major,
        );
        expect(theme?.fontScheme.minorFont.fonts.find((f) => f.script === 'Hans')?.typeface).toBe(
            minor,
        );
        expect(style(5)?.font?.color?.partModel.theme).toBe(4);
        expect(style(17)?.font?.color?.partModel).toMatchObject({
            theme: 4,
            tint: 0.39997558519241921,
        });
        expect(style(26)?.font?.color?.partModel.rgb).toBe('FF123456');
        expect(style(30)?.font).toMatchObject({ scheme: 'major', name: major });
        expect(style(31)?.font).toMatchObject({ scheme: 'minor', name: minor });
        expect([32, 33].map((i) => style(i)?.font?.name)).toEqual(['Courier New', 'Courier New']);
    });

    it('自定义调色板与索引引用分别保存', () => {
        const { wb, style } = load('synthetic', 'indexed-font-palette');
        const palette = wb.parts.styles()?.colors?.indexedColors;
        expect(palette).toHaveLength(64);
        expect(palette?.[10]?.rgb).toBe('FF110A44');
        expect(palette?.[12]?.rgb).toBe('FF110C44');
        expect([22, 23, 24].map((i) => style(i)?.font?.color?.partModel.indexed)).toEqual([
            10, 12, 64,
        ]);
        expect(style(29)?.font?.color?.partModel).toMatchObject({ indexed: 10, tint: 0.4 });
    });
});

describe('数字格式编号与格式串', () => {
    it('没有声明时仅解析 ECMA-376 §18.8.30 的通用格式，保留标准中的空格和标点', () => {
        const { style } = load('synthetic', 'implicit-number-formats');
        const codes = Array.from({ length: 50 }, (_, id) => style(id + 1)?.numFmt.formatCode);
        expect(codes.slice(0, 5)).toEqual(['General', '0', '0.00', '#,##0', '#,##0.00']);
        expect(codes.slice(9, 23)).toEqual([
            '0%',
            '0.00%',
            '0.00E+00',
            '# ?/?',
            '# ??/??',
            'mm-dd-yy',
            'd-mmm-yy',
            'd-mmm',
            'mmm-yy',
            'h:mm AM/PM',
            'h:mm:ss AM/PM',
            'h:mm',
            'h:mm:ss',
            'm/d/yy h:mm',
        ]);
        expect(codes.slice(37, 41)).toEqual([
            '#,##0 ;(#,##0)',
            '#,##0 ;[Red](#,##0)',
            '#,##0.00;(#,##0.00)',
            '#,##0.00;[Red](#,##0.00)',
        ]);
        expect(codes.slice(45)).toEqual(['mm:ss', '[h]:mm:ss', 'mmss.0', '##0.0E+0', '@']);
        expect(codes.filter((code) => code !== undefined)).toHaveLength(28);
    });

    it('逐格对照 0–49 在中文 Excel 重存后的编号与显式格式表', () => {
        const input = load('synthetic', 'implicit-number-formats');
        const saved = load('excel-resaved', 'implicit-number-formats');
        const remap = new Map([
            [27, 57],
            [28, 58],
            [29, 58],
            [34, 55],
            [35, 56],
            [36, 57],
        ]);
        for (let id = 0; id < 50; id++) {
            expect(input.style(id + 1)?.numFmt.id).toBe(id);
            expect(input.style(id + 1)?.numFmt.partModel).toBeUndefined();
            expect(saved.style(id + 1)?.numFmt.id).toBe(remap.get(id) ?? id);
        }
        expect(
            saved.wb.parts
                .styles()
                ?.numFmts.map((f) => f.numFmtId)
                .sort((a, b) => a - b),
        ).toEqual([5, 6, 7, 8, 23, 24, 25, 26, 41, 42, 43, 44]);
        expect(saved.style(6)?.numFmt.formatCode).toContain('¥');
    });

    it('显式声明的 14 和 165 经 Excel 重编号后保留小数格式', () => {
        for (const source of ['synthetic', 'excel-resaved'] as const) {
            const { style } = load(source, 'explicit-date-id-override');
            expect([1, 2, 3, 4].map((i) => style(i)?.numFmt.id)).toEqual(
                source === 'synthetic' ? [14, 165, 2, 0] : [176, 177, 2, 0],
            );
            expect([1, 2, 3, 4].map((i) => style(i)?.numFmt.formatCode)).toEqual([
                '0.00000',
                '0.0000',
                '0.00',
                'General',
            ]);
        }
    });
});

describe('颜色来源与字体方案', () => {
    it('保留同一节点上的多种颜色声明和反向书写的属性', () => {
        const { style } = load('synthetic', 'font-color-priority');
        for (let row = 5; row <= 15; row++) {
            expect(style(row)?.font?.color?.partModel).toEqual(
                style(row + 11)?.font?.color?.partModel,
            );
        }
        expect(style(15)?.font?.color?.partModel).toMatchObject({
            theme: 4,
            rgb: 'FF22CC88',
            indexed: 10,
            auto: true,
        });
    });
    it('字体、填充前景和下边框中的相同颜色声明', () => {
        const { style } = load('synthetic', 'automatic-component-colors');
        for (let row = 1; row <= 10; row++) {
            const s = style(row);
            const color = s?.font?.color?.partModel;
            expect(color).toBeDefined();
            expect(s?.fill?.fgColor?.partModel).toEqual(color);
            expect(s?.border?.bottom?.color?.partModel).toEqual(color);
            expect(s?.fill?.fgColor?.rgb).toBe(s?.font?.color?.rgb);
            expect(s?.border?.bottom?.color?.rgb).toBe(s?.font?.color?.rgb);
        }
        expect(style(1)?.font?.color?.partModel.auto).toBe(true);
        expect(style(2)?.font?.color?.partModel.auto).toBe(false);
    });
    it('主题字体方案、字符集和显式字体名称分别保存', () => {
        const { style } = load('synthetic', 'theme-font-scripts');
        const charsets = [undefined, 0, 128, 134, 136];
        for (let i = 0; i < 60; i++) {
            const font = style(i + 1)?.font;
            expect(font?.name).toBe('Courier New');
            expect(font?.partModel.charset).toBe(charsets[Math.floor(i / 12)]);
            expect(font?.scheme).toBe(['major', 'minor', 'none'][Math.floor(i / 4) % 3]);
        }
    });
});

describe('高编号及重复数字格式', () => {
    it('逐项验证高编号及重存后合并的等价格式', () => {
        const input = load('synthetic', 'high-number-format-ids');
        const saved = load('excel-resaved', 'high-number-format-ids');
        const ids = [...Array.from({ length: 114 }, (_, i) => i + 50), 164, 165, 176, 190, 200];
        const normalized = [
            57, 58, 57, 58, 58, 55, 56, 57, 58, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14, 14, 15,
            16, 17, 20, 21, 22, 45, 46, 47,
        ];
        ids.forEach((id, i) => {
            expect(input.style(i + 1)?.numFmt.id).toBe(id);
            expect(input.style(i + 1)?.numFmt.partModel).toBeUndefined();
            expect(input.style(i + 1)?.numFmt.formatCode).toBeUndefined();
            expect(saved.style(i + 1)?.numFmt.id).toBe(normalized[i] ?? 0);
        });
    });
    it('重复编号原样保留，门面查询取最后一条声明并与重存件一致', () => {
        const input = load('synthetic', 'duplicate-number-format');
        const numFmts = input.wb.parts.styles()?.numFmts;
        expect(numFmts?.filter((f) => f.numFmtId === 164).map((f) => f.formatCode)).toEqual([
            '0.000',
            '0.00000',
        ]);
        expect(input.style(1)?.numFmt.id).toBe(164);
        expect(input.style(1)?.numFmt.partModel).toBe(numFmts?.[2]);
        expect(input.style(1)?.numFmt.formatCode).toBe('0.00000');
        expect([1, 2, 3].map((i) => input.style(i)?.numFmt.formatCode)).toEqual([
            '0.00000',
            '0.0000',
            '0.000',
        ]);
        const saved = load('excel-resaved', 'duplicate-number-format');
        expect([1, 2, 3].map((i) => saved.style(i)?.numFmt.formatCode)).toEqual([
            '0.00000',
            '0.0000',
            '0.000',
        ]);
    });
});
