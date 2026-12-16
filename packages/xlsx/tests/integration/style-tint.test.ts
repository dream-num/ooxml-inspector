import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';

// 仅用于检验实测读数的候选模型。输入为 Excel 打开前的 RGB 和 tint。
function tintRgb(rgb: string, q: number) {
    if (q === 0) return rgb;
    const value = Number.parseInt(rgb, 16);
    const r = value >>> 16;
    const g = (value >>> 8) & 255;
    const b = value & 255;
    const max = Math.max(r, g, b);
    const min = Math.min(r, g, b);
    const delta = max - min;
    const sum = max + min;
    const light = Math.round((sum * 240) / 510);
    const sat = delta === 0 ? 0 : Math.round((delta * 240) / (light <= 120 ? sum : 510 - sum));
    const distance = (channel: number) =>
        delta === 0 ? 0 : Math.round(((max - channel) * 40) / delta);
    const hue =
        r === max
            ? distance(b) - distance(g)
            : g === max
              ? 80 + distance(r) - distance(b)
              : 160 + distance(g) - distance(r);
    // 变亮时分别截断两个乘积，合并后取整会丢失边界差异。
    const scale = (x: number) => Math.floor((x * (32767 - Math.abs(q))) / 32767);
    const l = q < 0 ? scale(light) : scale(light) + 240 - scale(240);
    const high =
        l <= 120 ? Math.round((l * (240 + sat)) / 240) : l + sat - Math.round((l * sat) / 240);
    const low = 2 * l - high;
    function channel(offset: number) {
        const h = (hue + offset + 240) % 240;
        const ramp = (x: number) => low + Math.round(((high - low) * x) / 40);
        const v = h < 40 ? ramp(h) : h < 120 ? high : h < 160 ? ramp(160 - h) : low;
        return Math.round((v * 255) / 240)
            .toString(16)
            .padStart(2, '0');
    }
    return (channel(80) + channel(0) + channel(-80)).toUpperCase();
}

it('用实测字体 RGB 和重存 tint 核对亮度取整模型', () => {
    const url = new URL('../../../../docs/research/xlsx/styles/font-tint.csv', import.meta.url);
    const rows = readFileSync(url, 'utf8').trim().split(/\r?\n/).slice(1);
    expect(rows).toHaveLength(408);
    for (const row of rows) {
        const [sample, cell, rgb, tint, excelRgb, savedTint] = row.split(',');
        if (!rgb || !excelRgb || !tint || !savedTint) throw new Error(row);
        const q = Math.trunc(Number(tint) * 32767);
        expect(tintRgb(rgb, q), `${sample} ${cell}`).toBe(excelRgb);
        expect(q / 32767, `${sample} ${cell}`).toBeCloseTo(Number(savedTint), 12);
    }
});
