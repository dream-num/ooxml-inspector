import type { ThemePart } from '@ooxml-inspector/drawingml';
import { XlsxError } from '../errors.js';
import type { StyleColor, StylesPart } from '../parts/styles/index.js';

/**
 * 样式颜色声明及其按工作簿内容解析的颜色。
 * @public
 */
export interface FColor {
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

function baseColor(color: StyleColor, styles: StylesPart, loadTheme: () => ThemePart | undefined) {
    const { auto, indexed, rgb, theme } = color;
    // 多个来源并存时不猜测应用程序的优先级。auto=false 不指定颜色。
    if (auto || [indexed, rgb, theme].filter((v) => v !== undefined).length !== 1) return undefined;
    if (rgb !== undefined) return rgb.slice(2);
    if (indexed !== undefined) {
        if (indexed === 64 || indexed === 65) return undefined;
        const palette = styles.colors?.indexedColors;
        if (indexed >= defaultPalette.length || (palette?.length && indexed >= palette.length)) {
            throw new XlsxError('INVALID_STYLES', `Invalid indexed=${indexed} in ${styles.path}`, {
                path: styles.path,
            });
        }
        return palette?.length ? palette[indexed]?.rgb?.slice(2) : defaultPalette[indexed];
    }
    if (theme === undefined) return undefined;
    const slot = themeSlots[theme];
    if (!slot) {
        throw new XlsxError('INVALID_STYLES', `Invalid theme=${theme} in ${styles.path}`, {
            path: styles.path,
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
    const light = (Math.max(...channels) + Math.min(...channels)) / 2;
    const target = tint < 0 ? light + light * tint : light + (255 - light) * tint;
    // 保持色相和饱和度时，各通道相对亮度的偏差随 min(L, 255-L) 等比缩放。
    const radius = Math.min(light, 255 - light);
    const scale = radius === 0 ? 0 : Math.min(target, 255 - target) / radius;
    return channels
        .map((channel) => {
            const result = Math.round(target + (channel - light) * scale);
            return result.toString(16).padStart(2, '0');
        })
        .join('')
        .toUpperCase();
}

export function createColor(
    partModel: StyleColor,
    styles: StylesPart,
    loadTheme: () => ThemePart | undefined,
): FColor {
    return {
        partModel,
        get rgb() {
            const base = baseColor(partModel, styles, loadTheme);
            return base === undefined ? undefined : applyTint(base, partModel.tint ?? 0);
        },
    };
}
