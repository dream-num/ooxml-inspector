import { XlsxError } from '../errors.js';
import type {
    Border,
    CellAlignment,
    CellProtection,
    Fill,
    Font,
    NumFmt,
    StylesPart,
    Xf,
} from '../parts/styles/index.js';

/**
 * 对应工作簿中一条显式引用的 cellXfs 记录，仅解引用直接声明的组件。
 * @public
 */
export interface FDeclaredStyle {
    /** cellXfs 中的零基索引。 */
    readonly index: number;
    readonly partModel: Xf;
    readonly font: Font | undefined;
    readonly fill: Fill | undefined;
    readonly border: Border | undefined;
    /** 仅返回文件中匹配的显式定义，不补内建格式串。 */
    readonly numFmt: NumFmt | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
}

/** 每个工作簿共享一个按需查询入口。 */
export function createDeclaredStyleLookup(load: () => StylesPart | undefined) {
    const cache = new Map<number, FDeclaredStyle>();
    let formats: Map<number, NumFmt | null> | undefined;
    function findFormat(styles: StylesPart, id: number | undefined): NumFmt | undefined {
        if (id === undefined) return undefined;
        if (!formats) {
            formats = new Map();
            for (const fmt of styles.numFmts) {
                // null 标记歧义，只在访问该 ID 时报告。
                formats.set(fmt.numFmtId, formats.has(fmt.numFmtId) ? null : fmt);
            }
        }
        const fmt = formats.get(id);
        if (fmt === null) {
            throw new XlsxError('INVALID_STYLES', `Duplicate numFmtId=${id} in ${styles.path}`, {
                path: styles.path,
            });
        }
        return fmt;
    }

    return (index: number | undefined, path: string): FDeclaredStyle | undefined => {
        if (index === undefined) return undefined;
        const cached = cache.get(index);
        if (cached) return cached;
        const styles = load();
        const xf = styles?.cellXfs[index];
        if (!styles || !xf) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Missing cellXfs[${index}] referenced by ${path}`,
                { path },
            );
        }
        const style: FDeclaredStyle = {
            index,
            partModel: xf,
            alignment: xf.alignment,
            protection: xf.protection,
            get numFmt() {
                return findFormat(styles, xf.numFmtId);
            },
            get font() {
                return component(styles.fonts, xf.fontId, 'fontId', index, styles.path);
            },
            get fill() {
                return component(styles.fills, xf.fillId, 'fillId', index, styles.path);
            },
            get border() {
                return component(styles.borders, xf.borderId, 'borderId', index, styles.path);
            },
        };
        cache.set(index, style);
        return style;
    };
}

function component<T>(
    items: readonly T[],
    id: number | undefined,
    field: string,
    index: number,
    path: string,
): T | undefined {
    if (id === undefined) return undefined;
    const item = items[id];
    if (item === undefined) {
        throw new XlsxError(
            'INVALID_STYLES',
            `Invalid cellXfs[${index}].${field}=${id} in ${path}`,
            { path },
        );
    }
    return item;
}
