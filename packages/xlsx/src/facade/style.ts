import type { ThemePart } from '@ooxml-inspector/drawingml';
import { XlsxError } from '../errors.js';
import type {
    CellAlignment,
    CellProtection,
    CellStyle,
    Dxf,
    NumFmt,
    StyleColor,
    StylesPart,
    Xf,
} from '../parts/styles/index.js';
import { type FBorder, createBorder } from './border.js';
import { type FStyleColor, createStyleColor } from './color.js';
import { type FFill, createFill } from './fill.js';
import type { FFont } from './font.js';
import { createFont } from './font.js';
import type { FNumberFormat } from './number-format.js';
import { createNumberFormatLookup } from './number-format.js';
import { normalizeName } from './shared/name-match.js';

/**
 * XF 或差量格式内嵌的对齐声明。textRotation 和 readingOrder 保留文件中的数字编码。
 * @public
 */
export interface FAlignment extends CellAlignment {
    readonly partModel: CellAlignment;
}

/**
 * XF 或差量格式内嵌的保护声明。保留省略的属性，不判断工作表保护是否生效。
 * @public
 */
export interface FProtection extends CellProtection {
    readonly partModel: CellProtection;
}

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
    readonly font: FFont | undefined;
    readonly fill: FFill | undefined;
    readonly border: FBorder | undefined;
    readonly numFmt: FNumberFormat | undefined;
    readonly alignment: FAlignment | undefined;
    readonly protection: FProtection | undefined;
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
    readonly font: FFont | undefined;
    readonly fill: FFill | undefined;
    readonly border: FBorder | undefined;
    readonly numFmt: FNumberFormat;
    readonly alignment: FAlignment | undefined;
    readonly protection: FProtection | undefined;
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
    readonly font: FFont | undefined;
    readonly fill: FFill | undefined;
    readonly border: FBorder | undefined;
    readonly numFmt: FNumberFormat | undefined;
    readonly alignment: FAlignment | undefined;
    readonly protection: FProtection | undefined;
}

/**
 * 差量格式（dxf）语义视图，来自样式表 dxfs[dxfId] 或规则内联的 x14:dxf。
 * @public
 */
export interface FDifferentialStyle {
    readonly partModel: Dxf;
    readonly font: FFont | undefined;
    readonly fill: FFill | undefined;
    readonly border: FBorder | undefined;
    readonly numFmt: FNumberFormat | undefined;
    readonly alignment: FAlignment | undefined;
    readonly protection: FProtection | undefined;
}

export interface StyleLookup {
    differential(index: number, path: string): FDifferentialStyle;
    inlineDifferential(dxf: Dxf, path: string): FDifferentialStyle;
    namedStyles(): readonly FNamedStyle[];
    namedStyle(name: string): FNamedStyle | undefined;
    normalStyle(): FNamedStyle | undefined;
    declared(index: number | undefined, path: string): FDeclaredStyle | undefined;
    selected(index: number | undefined, path: string): FStyle | undefined;
}

/** 每个工作簿共享一个按需查询入口。 */
export function createStyleLookup(
    load: () => StylesPart | undefined,
    loadTheme: () => ThemePart | undefined,
): StyleLookup {
    interface Entry {
        styles: StylesPart;
        direct: FDeclaredStyle;
        selected?: FStyle;
    }
    const cache = new Map<number, Entry>();
    const components = createComponents(load, loadTheme);
    const differentials = new Map<number, FDifferentialStyle>();
    const inline = new Map<Dxf, FDifferentialStyle>();

    function wrapDxf(dxf: Dxf, path: string): FDifferentialStyle {
        return {
            partModel: dxf,
            get font() {
                return components.font(path, dxf.font);
            },
            get fill() {
                return components.fill(path, dxf.fill);
            },
            get border() {
                return components.border(path, dxf.border);
            },
            get numFmt() {
                return components.numFmt(path, dxf.numFmt);
            },
            get alignment() {
                return components.alignment(path, dxf.alignment);
            },
            get protection() {
                return components.protection(path, dxf.protection);
            },
        };
    }

    const findFormat = createNumberFormatLookup();
    let names: ReturnType<typeof indexNamedStyles> | undefined;
    function named(styles: StylesPart) {
        names ??= indexNamedStyles(styles, findFormat, components);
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
            get alignment() {
                return components.alignment(styles.path, xf.alignment);
            },
            get protection() {
                return components.protection(styles.path, xf.protection);
            },
            get numFmt() {
                return xf.numFmtId === undefined ? undefined : findFormat(styles, xf.numFmtId);
            },
            get font() {
                return components.font(
                    styles.path,
                    component(styles.fonts, xf.fontId, 'fontId', record, styles.path),
                );
            },
            get fill() {
                return components.fill(
                    styles.path,
                    component(styles.fills, xf.fillId, 'fillId', record, styles.path),
                );
            },
            get border() {
                return components.border(
                    styles.path,
                    component(styles.borders, xf.borderId, 'borderId', record, styles.path),
                );
            },
        };
        const entry = { styles, direct };
        cache.set(index, entry);
        return entry;
    }

    return {
        differential(index, path) {
            const cached = differentials.get(index);
            if (cached) return cached;
            const styles = load();
            const dxf = styles?.dxfs[index];
            if (!styles || !dxf) {
                throw new XlsxError(
                    'INVALID_STYLES',
                    `Missing dxfs[${index}] referenced by ${path}`,
                    { path },
                );
            }
            const style = wrapDxf(dxf, styles.path);
            differentials.set(index, style);
            return style;
        },
        inlineDifferential(dxf, path) {
            const cached = inline.get(dxf);
            if (cached) return cached;
            const style = wrapDxf(dxf, path);
            inline.set(dxf, style);
            return style;
        },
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
                get alignment() {
                    return direct.alignment;
                },
                get protection() {
                    return direct.protection;
                },
                get numFmt() {
                    return findFormat(styles, numFmtId);
                },
                get font() {
                    return direct.font ?? components.font(styles.path, styles.fonts[0]);
                },
                get fill() {
                    return direct.fill ?? components.fill(styles.path, styles.fills[0]);
                },
                get border() {
                    return direct.border ?? components.border(styles.path, styles.borders[0]);
                },
            };
            entry.selected = style;
            return style;
        },
    };
}

// 按工作簿缓存组件，多个 XF 引用同一条记录时共享门面。
function createComponents(
    load: () => StylesPart | undefined,
    loadTheme: () => ThemePart | undefined,
) {
    function lookup<T, V extends object>(
        wrap: (item: T, color: (value: StyleColor) => FStyleColor) => V,
    ) {
        const cache = new Map<T, V>();
        return (path: string, item: T | undefined): V | undefined => {
            if (item === undefined) return undefined;
            const cached = cache.get(item);
            if (cached) return cached;
            const value = wrap(item, (color) => createStyleColor(color, load, loadTheme, path));
            cache.set(item, value);
            return value;
        };
    }
    return {
        numFmt: lookup(
            (partModel: NumFmt): FNumberFormat => ({
                id: partModel.numFmtId,
                formatCode: partModel.formatCode,
                partModel,
            }),
        ),
        font: lookup(createFont),
        fill: lookup(createFill),
        border: lookup(createBorder),
        alignment: lookup((partModel: CellAlignment): FAlignment => ({ ...partModel, partModel })),
        protection: lookup(
            (partModel: CellProtection): FProtection => ({ ...partModel, partModel }),
        ),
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
    findFormat: ReturnType<typeof createNumberFormatLookup>,
    components: ReturnType<typeof createComponents>,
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
                return components.font(
                    styles.path,
                    component(styles.fonts, this.xf.fontId, 'fontId', record, styles.path),
                );
            },
            get fill() {
                return components.fill(
                    styles.path,
                    component(styles.fills, this.xf.fillId, 'fillId', record, styles.path),
                );
            },
            get border() {
                return components.border(
                    styles.path,
                    component(styles.borders, this.xf.borderId, 'borderId', record, styles.path),
                );
            },
            get numFmt() {
                const id = this.xf.numFmtId;
                return id === undefined ? undefined : findFormat(styles, id);
            },
            get alignment() {
                return components.alignment(styles.path, this.xf.alignment);
            },
            get protection() {
                return components.protection(styles.path, this.xf.protection);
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
