import type { ThemePart } from '@ooxml-inspector/drawingml';
import { XlsxError } from '../errors.js';
import type { StyleColor, StylesPart } from '../parts/styles/index.js';

/**
 * SpreadsheetML 样式颜色声明及其按工作簿内容解析的颜色。
 * @public
 */
export interface FStyleColor {
    readonly partModel: StyleColor;
    /** 应用 tint 后的六位大写 RRGGBB。无法确定时返回 undefined。 */
    readonly rgb: string | undefined;
}

// SpreadsheetML 的前四个槽位与 DrawingML 主题子元素的排列顺序不同。
const themeSlots = [
    'lt1',
    'dk1',
    'lt2',
    'dk2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
] as const;

// ECMA-376 第四版 Part 1 §18.8.27，去掉 ARGB 高字节。
const defaultPalette = [
    '000000',
    'FFFFFF',
    'FF0000',
    '00FF00',
    '0000FF',
    'FFFF00',
    'FF00FF',
    '00FFFF',
    '000000',
    'FFFFFF',
    'FF0000',
    '00FF00',
    '0000FF',
    'FFFF00',
    'FF00FF',
    '00FFFF',
    '800000',
    '008000',
    '000080',
    '808000',
    '800080',
    '008080',
    'C0C0C0',
    '808080',
    '9999FF',
    '993366',
    'FFFFCC',
    'CCFFFF',
    '660066',
    'FF8080',
    '0066CC',
    'CCCCFF',
    '000080',
    'FF00FF',
    'FFFF00',
    '00FFFF',
    '800080',
    '800000',
    '008080',
    '0000FF',
    '00CCFF',
    'CCFFFF',
    'CCFFCC',
    'FFFF99',
    '99CCFF',
    'FF99CC',
    'CC99FF',
    'FFCC99',
    '3366FF',
    '33CCCC',
    '99CC00',
    'FFCC00',
    'FF9900',
    'FF6600',
    '666699',
    '969696',
    '003366',
    '339966',
    '003300',
    '333300',
    '993300',
    '993366',
    '333399',
    '333333',
];

function rgbBase(rgb: string): string {
    // Excel 重存时将显式空白 rgb 写为 FF000000，先确定基色再应用 tint。
    if (rgb.trim() === '') return '000000';
    return rgb.length === 8 ? rgb.slice(2) : rgb;
}

function baseColor(
    color: StyleColor,
    load: () => StylesPart | undefined,
    loadTheme: () => ThemePart | undefined,
    sourcePath: string,
) {
    const { auto, indexed, rgb, theme } = color;
    const explicitCount = [indexed, rgb, theme].filter((v) => v !== undefined).length;
    // 多个显式来源并存时不猜测应用程序的优先级；仅在唯一显式来源为 rgb 时忽略同时声明的 auto="1"。
    if (explicitCount !== 1) return undefined;
    if (rgb !== undefined) return rgbBase(rgb);
    if (auto) return undefined;
    if (indexed !== undefined) {
        if (indexed === 64 || indexed === 65) return undefined;
        if (indexed >= defaultPalette.length) {
            throw new XlsxError('INVALID_STYLES', `Invalid indexed=${indexed} in ${sourcePath}`, {
                path: sourcePath,
            });
        }
        const palette = load()?.colors?.indexedColors;
        if (palette && indexed < palette.length) {
            const entryRgb = palette[indexed]?.rgb;
            return entryRgb === undefined ? undefined : rgbBase(entryRgb);
        }
        return defaultPalette[indexed];
    }
    if (theme === undefined) return undefined;
    const slot = themeSlots[theme];
    if (!slot) {
        throw new XlsxError('INVALID_STYLES', `Invalid theme=${theme} in ${sourcePath}`, {
            path: sourcePath,
        });
    }
    const source = loadTheme()?.themeElements.clrScheme[slot];
    if (!source || source.transforms.length) return undefined;
    if (source.type === 'srgbClr') return source.val;
    if (source.type === 'sysClr') return source.lastClr;
    return undefined;
}

// ECMA-376 Part 1 §18.3.1.15。HLS 亮度范围为 0–255，最后一次性取整。
function applyTint(rgb: string, tint: number): string {
    if (tint === 0) return rgb.toUpperCase();
    const value = Number.parseInt(rgb, 16);
    const channels = [value >> 16, (value >> 8) & 255, value & 255];
    // 将已解析系数的十进制表示写成分数。浮点中间值会让 5.5 等边界向下取整。
    const [decimal = '', exponent = '0'] = tint.toString().split('e');
    const [whole = '', fraction = ''] = decimal.split('.');
    const numerator = BigInt(whole + fraction);
    const denominator = 10n ** BigInt(fraction.length - Number(exponent));

    // 亮度用 2L 表示，范围 0–510。目标亮度和目标半径均保留公分母。
    const light = BigInt(Math.max(...channels) + Math.min(...channels));
    const target = light * denominator + (tint < 0 ? light : 510n - light) * numerator;
    const targetRadius = target <= 255n * denominator ? target : 510n * denominator - target;
    // 保持色相和饱和度时，各通道偏差随半径等比缩放。纯黑和纯白的偏差恒为零。
    const radius = (light <= 255n ? light : 510n - light) || 1n;
    const half = denominator * radius;
    return channels
        .map((channel) => {
            const scaled = target * radius + (2n * BigInt(channel) - light) * targetRadius;
            const result = (scaled + half) / (2n * half);
            return result.toString(16).padStart(2, '0');
        })
        .join('')
        .toUpperCase();
}

export function createStyleColor(
    partModel: StyleColor,
    load: () => StylesPart | undefined,
    loadTheme: () => ThemePart | undefined,
    sourcePath: string,
): FStyleColor {
    return {
        partModel,
        get rgb() {
            const base = baseColor(partModel, load, loadTheme, sourcePath);
            return base === undefined ? undefined : applyTint(base, partModel.tint ?? 0);
        },
    };
}
