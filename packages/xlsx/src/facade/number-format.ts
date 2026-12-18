import { XlsxError } from '../errors.js';
import type { NumFmt, StylesPart } from '../parts/styles/index.js';

/**
 * 按编号解析或由差量格式内联声明的数字格式。
 * @public
 */
export interface FNumberFormat {
    readonly id: number;
    /** 显式定义优先，否则查询 OOXML 通用内建格式。 */
    readonly formatCode: string | undefined;
    /** 按编号匹配的显式定义或差量格式的内联定义。 */
    readonly partModel: NumFmt | undefined;
}

// ECMA-376 第四版 Part 1 §18.8.30 All Languages。保留 37、38 的空格和 47 的标准写法。
const builtinCodes = new Map<number, string>([
    [0, 'General'],
    [1, '0'],
    [2, '0.00'],
    [3, '#,##0'],
    [4, '#,##0.00'],
    [9, '0%'],
    [10, '0.00%'],
    [11, '0.00E+00'],
    [12, '# ?/?'],
    [13, '# ??/??'],
    [14, 'mm-dd-yy'],
    [15, 'd-mmm-yy'],
    [16, 'd-mmm'],
    [17, 'mmm-yy'],
    [18, 'h:mm AM/PM'],
    [19, 'h:mm:ss AM/PM'],
    [20, 'h:mm'],
    [21, 'h:mm:ss'],
    [22, 'm/d/yy h:mm'],
    [37, '#,##0 ;(#,##0)'],
    [38, '#,##0 ;[Red](#,##0)'],
    [39, '#,##0.00;(#,##0.00)'],
    [40, '#,##0.00;[Red](#,##0.00)'],
    [45, 'mm:ss'],
    [46, '[h]:mm:ss'],
    [47, 'mmss.0'],
    [48, '##0.0E+0'],
    [49, '@'],
]);

export function createNumberFormatLookup() {
    const cache = new Map<number, FNumberFormat>();
    let definitions: Map<number, NumFmt | null> | undefined;

    function definition(styles: StylesPart, id: number): NumFmt | undefined {
        if (!definitions) {
            definitions = new Map();
            for (const fmt of styles.numFmts) {
                const key = fmt.numFmtId;
                definitions.set(key, definitions.has(key) ? null : fmt);
            }
        }
        const match = definitions.get(id);
        if (match === null) {
            throw new XlsxError('INVALID_STYLES', `Duplicate numFmtId=${id} in ${styles.path}`, {
                path: styles.path,
            });
        }
        return match;
    }

    return (styles: StylesPart, id: number): FNumberFormat => {
        const cached = cache.get(id);
        if (cached) return cached;
        const format: FNumberFormat = {
            id,
            get partModel() {
                return definition(styles, id);
            },
            get formatCode() {
                return this.partModel?.formatCode ?? builtinCodes.get(id);
            },
        };
        cache.set(id, format);
        return format;
    };
}
