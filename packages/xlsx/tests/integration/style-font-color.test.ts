import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

function fixture(name: string) {
    return readFileSync(new URL(`../fixtures/${name}.xlsx`, import.meta.url));
}

function colors(bytes: Uint8Array) {
    const ws = openWorkbook(bytes).worksheetAt(0);
    if (!ws) throw new Error('Missing sheet');
    return (row: number) => ws.cell(row, 1).style()?.font?.color;
}

const input = fixture('synthetic/styles/theme-version');

describe('字体颜色解析', () => {
    it('按工作簿实际保存的槽位解析，包括系统色 lastClr，重存前后分别取色', () => {
        const color = colors(input);
        expect(Array.from({ length: 12 }, (_, i) => color(i + 1)?.rgb)).toEqual([
            'FFFFFF',
            '000000',
            'E8E8E8',
            '0E2841',
            '8030A0',
            'E97132',
            '196B24',
            '0F9ED5',
            'A02B93',
            '4EA72E',
            '467886',
            '96607D',
        ]);
        expect(color(17)?.rgb).toBe('B974D5');
        expect(color(28)?.rgb).toBe('46B1E1');
        expect(color(26)?.rgb).toBe('123456');
        expect(color(27)?.rgb).toBe('123456');
        const saved = colors(fixture('excel-resaved/styles/theme-version'));
        expect(saved(5)?.rgb).toBe('156082');
        expect(saved(17)?.rgb).toBe('46B1E1');
    });

    it('索引色使用各工作簿的调色板，自动与系统颜色不推定为黑白', () => {
        const base = colors(input);
        const custom = colors(fixture('synthetic/styles/indexed-font-palette'));
        expect([22, 23, 29].map((i) => base(i)?.rgb)).toEqual(['FF0000', '0000FF', 'FF6666']);
        expect([22, 23, 29].map((i) => custom(i)?.rgb)).toEqual(['110A44', '110C44', '3720DB']);
        expect(base(24)?.rgb).toBeUndefined();
        expect(base(25)?.rgb).toBeUndefined();
    });

    it('多来源声明仅在 auto="1" 与 rgb 共存时采用 rgb，其余组合不应用 Excel 优先级', () => {
        const color = colors(fixture('synthetic/styles/font-color-priority'));
        for (let row = 5; row <= 26; row++) {
            expect(color(row)).toBeDefined();
            expect(color(row)?.rgb).toBe(row === 9 || row === 20 ? '22CC88' : undefined);
        }
    });

    it('读取字体与非主题颜色无需解析损坏的主题', () => {
        const files = unzipSync(input);
        files['xl/theme/theme1.xml'] = strToU8('<wrong/>');
        const color = colors(zipSync(files));
        expect(color(5)?.partModel.theme).toBe(4);
        expect(color(22)?.rgb).toBe('FF0000');
        expect(color(28)?.rgb).toBe('46B1E1');
        expect(() => color(5)?.rgb).toThrowError(
            expect.objectContaining({ code: 'INVALID_THEME' }),
        );
    });

    it('系统色缺少 lastClr、未支持的颜色类型和变换均不猜测 RGB', () => {
        const files = unzipSync(input);
        const theme = files['xl/theme/theme1.xml'];
        if (!theme) throw new Error('Missing theme');
        files['xl/theme/theme1.xml'] = strToU8(
            strFromU8(theme)
                .replace(' lastClr="000000"', '')
                .replace(
                    '<a:srgbClr val="8030A0"/>',
                    '<a:srgbClr val="8030A0"><a:shade val="50000"/></a:srgbClr>',
                )
                .replace('<a:srgbClr val="E97132"/>', '<a:prstClr val="red"/>'),
        );
        const color = colors(zipSync(files));
        for (const row of [2, 5, 6, 17]) expect(color(row)?.rgb).toBeUndefined();
    });
});
