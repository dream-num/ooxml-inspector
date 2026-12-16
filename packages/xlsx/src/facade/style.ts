import { XlsxError } from '../errors.js';
import type {
    Border,
    CellAlignment,
    CellProtection,
    CellStyle,
    Fill,
    Font,
    NumFmt,
    StylesPart,
    Xf,
} from '../parts/styles/index.js';
import { normalizeName } from './shared/name-match.js';

/**
 * 对应工作簿中一条显式引用的 cellXfs 记录，仅解引用直接声明的组件。
 * @public
 */
export interface FDeclaredStyle {
    /** cellXfs 中的零基索引。 */
    readonly index: number;
    readonly partModel: Xf;
    /** 只按显式 xfId 反查命名样式。 */
    readonly namedStyle: FNamedStyle | undefined;
    readonly font: Font | undefined;
    readonly fill: Fill | undefined;
    readonly border: Border | undefined;
    /** 仅返回文件中匹配的显式定义，不补内建格式串。 */
    readonly numFmt: NumFmt | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
}

/**
 * 工作簿默认或单元格坐标选中的基础样式。组件索引省略时查询第 0 项，保留 XF 原始声明。
 * @public
 */
export interface FStyle {
    /** cellXfs 中的零基索引。 */
    readonly index: number;
    readonly partModel: Xf;
    /** 按 xfId 反查命名样式，省略时按索引 0 查询。 */
    readonly namedStyle: FNamedStyle | undefined;
    readonly font: Font | undefined;
    readonly fill: Fill | undefined;
    readonly border: Border | undefined;
    /** 数字格式 ID，省略时为 0。 */
    readonly numFmtId: number;
    /** 仅返回文件中的显式定义，不补内建格式串。 */
    readonly numFmt: NumFmt | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
}

/**
 * 工作簿中的一条命名样式声明及其直接引用的格式。组件保留省略状态。
 * @public
 */
export interface FNamedStyle {
    readonly name: string | undefined;
    readonly builtinId: number | undefined;
    /** cellStyleXfs 中的零基索引。 */
    readonly xfId: number;
    readonly partModel: CellStyle;
    readonly xf: Xf;
    readonly font: Font | undefined;
    readonly fill: Fill | undefined;
    readonly border: Border | undefined;
    readonly numFmtId: number | undefined;
    /** 只读取显式定义的数字格式。 */
    readonly numFmt: NumFmt | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly protection: CellProtection | undefined;
}

export interface StyleLookup {
    namedStyles(): readonly FNamedStyle[];
    namedStyle(name: string): FNamedStyle | undefined;
    normalStyle(): FNamedStyle | undefined;
    declared(index: number | undefined, path: string): FDeclaredStyle | undefined;
    selected(index: number | undefined, path: string): FStyle | undefined;
}

/** 每个工作簿共享一个按需查询入口。 */
export function createStyleLookup(load: () => StylesPart | undefined): StyleLookup {
    interface Entry {
        styles: StylesPart;
        direct: FDeclaredStyle;
        selected?: FStyle;
    }
    const cache = new Map<number, Entry>();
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

    let names: ReturnType<typeof indexNamedStyles> | undefined;
    function named(styles: StylesPart) {
        names ??= indexNamedStyles(styles, findFormat);
        return names;
    }

    function reverse(styles: StylesPart, xfId: number | undefined): FNamedStyle | undefined {
        if (xfId === undefined && !styles.cellStyleXfs[0]) return undefined;
        const id = xfId ?? 0;
        requireStyleXf(styles, id);
        return named(styles).byXfId(id);
    }

    function resolve(index: number, path: string, implicit: boolean): Entry | undefined {
        const cached = cache.get(index);
        if (cached) return cached;
        const styles = load();
        const xf = styles?.cellXfs[index];
        if (!styles || !xf) {
            if (implicit) return undefined;
            throw new XlsxError(
                'INVALID_STYLES',
                `Missing cellXfs[${index}] referenced by ${path}`,
                { path },
            );
        }
        const record = `cellXfs[${index}]`;
        const direct: FDeclaredStyle = {
            index,
            partModel: xf,
            get namedStyle() {
                return xf.xfId === undefined ? undefined : reverse(styles, xf.xfId);
            },
            alignment: xf.alignment,
            protection: xf.protection,
            get numFmt() {
                return findFormat(styles, xf.numFmtId);
            },
            get font() {
                return component(styles.fonts, xf.fontId, 'fontId', record, styles.path);
            },
            get fill() {
                return component(styles.fills, xf.fillId, 'fillId', record, styles.path);
            },
            get border() {
                return component(styles.borders, xf.borderId, 'borderId', record, styles.path);
            },
        };
        const entry = { styles, direct };
        cache.set(index, entry);
        return entry;
    }

    return {
        namedStyles() {
            const styles = load();
            return styles ? named(styles).all : [];
        },
        namedStyle(name) {
            const styles = load();
            return styles && named(styles).byName(name);
        },
        normalStyle() {
            const styles = load();
            return styles && named(styles).normal();
        },
        declared(index, path) {
            return index === undefined ? undefined : resolve(index, path, false)?.direct;
        },
        selected(id, path) {
            const index = id ?? 0;
            const entry = resolve(index, path, id === undefined);
            if (!entry) return undefined;
            if (entry.selected) return entry.selected;
            const { styles, direct } = entry;
            const numFmtId = direct.partModel.numFmtId ?? 0;
            const style: FStyle = {
                index,
                partModel: direct.partModel,
                get namedStyle() {
                    return reverse(styles, direct.partModel.xfId);
                },
                alignment: direct.alignment,
                protection: direct.protection,
                numFmtId,
                get numFmt() {
                    return findFormat(styles, numFmtId);
                },
                get font() {
                    return direct.font ?? styles.fonts[0];
                },
                get fill() {
                    return direct.fill ?? styles.fills[0];
                },
                get border() {
                    return direct.border ?? styles.borders[0];
                },
            };
            entry.selected = style;
            return style;
        },
    };
}

function component<T>(
    items: readonly T[],
    id: number | undefined,
    field: string,
    record: string,
    path: string,
): T | undefined {
    if (id === undefined) return undefined;
    const item = items[id];
    if (item === undefined) {
        throw new XlsxError('INVALID_STYLES', `Invalid ${record}.${field}=${id} in ${path}`, {
            path,
        });
    }
    return item;
}

function requireStyleXf(styles: StylesPart, id: number): Xf {
    const xf = styles.cellStyleXfs[id];
    if (!xf) {
        throw new XlsxError('INVALID_STYLES', `Missing cellStyleXfs[${id}] in ${styles.path}`, {
            path: styles.path,
        });
    }
    return xf;
}

// 保留每条声明，只在单项查询命中歧义键时抛错。
function indexNamedStyles(
    styles: StylesPart,
    findFormat: (styles: StylesPart, id: number | undefined) => NumFmt | undefined,
) {
    const names = new Map<string, FNamedStyle | null>();
    const ids = new Map<number, FNamedStyle | null>();
    let normal: FNamedStyle | null | undefined;
    const all = styles.cellStyles.map((partModel): FNamedStyle => {
        const { name, builtinId, xfId } = partModel;
        const record = `cellStyleXfs[${xfId}]`;
        const item: FNamedStyle = {
            partModel,
            name,
            builtinId,
            xfId,
            get xf() {
                return requireStyleXf(styles, xfId);
            },
            get font() {
                return component(styles.fonts, this.xf.fontId, 'fontId', record, styles.path);
            },
            get fill() {
                return component(styles.fills, this.xf.fillId, 'fillId', record, styles.path);
            },
            get border() {
                return component(styles.borders, this.xf.borderId, 'borderId', record, styles.path);
            },
            get numFmtId() {
                return this.xf.numFmtId;
            },
            get numFmt() {
                return findFormat(styles, this.numFmtId);
            },
            get alignment() {
                return this.xf.alignment;
            },
            get protection() {
                return this.xf.protection;
            },
        };
        if (name !== undefined) {
            const key = normalizeName(name);
            names.set(key, names.has(key) ? null : item);
        }
        ids.set(xfId, ids.has(xfId) ? null : item);
        if (builtinId === 0) normal = normal === undefined ? item : null;
        return item;
    });

    function unique(match: FNamedStyle | null | undefined, key: string) {
        if (match === null) {
            throw new XlsxError('INVALID_STYLES', `Ambiguous cellStyle ${key} in ${styles.path}`, {
                path: styles.path,
            });
        }
        return match;
    }
    return {
        all,
        byName: (name: string) =>
            unique(names.get(normalizeName(name)), `name=${JSON.stringify(name)}`),
        byXfId: (id: number) => unique(ids.get(id), `xfId=${id}`),
        normal: () => unique(normal, 'builtinId=0'),
    };
}
