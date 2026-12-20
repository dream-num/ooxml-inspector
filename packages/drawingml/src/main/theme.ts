import type { Part } from '@ooxml-inspector/opc';
import { XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { PartParseContext } from '../common/diagnostics.js';
import { type ThemeObjectDefaults, readThemeObjectDefaults } from './theme-defaults.js';

import { createDrawingMlPartBase, isDrawingMlMainNs } from '../common/namespace.js';
import type { DrawingMlPartModel } from '../common/namespace.js';
import { trimXmlWs } from '../common/values.js';
import { DrawingMlError, type DrawingMlErrorCode } from '../errors.js';
import { readDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';
import type { DrawingEffectList } from './effects.js';
import { type DrawingScene3D, readDrawingScene3D } from './scene3d.js';
import {
    readDrawingEffectList,
    readDrawingFill,
    readDrawingLineProperties,
} from './shape-props.js';
import type { DrawingFill, DrawingLineProperties } from './shape-props.js';
import { type DrawingShape3D, readDrawingShape3D } from './shape3d.js';
import { readDrawingTextFontAttributes } from './text-font.js';
import type { DrawingTextFont } from './text-font.js';
import { readThemeExtLst } from './theme-extensions.js';
import type { ThemeExtension } from './theme-extensions.js';

/**
 * 主题颜色槽位索引枚举（`ST_ColorSchemeIndex`，ECMA-376 Part 1 §20.1.10.14）。
 * @public
 */
export type ColorSchemeIndex =
    | 'dk1'
    | 'lt1'
    | 'dk2'
    | 'lt2'
    | 'accent1'
    | 'accent2'
    | 'accent3'
    | 'accent4'
    | 'accent5'
    | 'accent6'
    | 'hlink'
    | 'folHlink';

/**
 * 主题 12 色调色板（`<a:clrScheme>`，ECMA-376 Part 1 §20.1.6.2 `CT_ColorScheme`）。
 * @public
 */
export interface ColorScheme {
    readonly name: string;
    readonly dk1: DrawingColor;
    readonly lt1: DrawingColor;
    readonly dk2: DrawingColor;
    readonly lt2: DrawingColor;
    readonly accent1: DrawingColor;
    readonly accent2: DrawingColor;
    readonly accent3: DrawingColor;
    readonly accent4: DrawingColor;
    readonly accent5: DrawingColor;
    readonly accent6: DrawingColor;
    readonly hlink: DrawingColor;
    readonly folHlink: DrawingColor;
}

/** 主题字体集合中的字体声明。 @public */
export type ThemeFont = DrawingTextFont;

/**
 * 特定书写系统的补充字体（`<a:font>`，ECMA-376 Part 1 §20.1.4.1.16 `CT_SupplementalFont`）。
 * @public
 */
export interface SupplementalFont {
    readonly script: string;
    readonly typeface: string;
}

/**
 * 主题字体集合（`<a:majorFont>` / `<a:minorFont>`，ECMA-376 Part 1 §20.1.4.1.24 `CT_FontCollection`）。
 * @public
 */
export interface FontCollection {
    readonly latin: ThemeFont;
    readonly ea: ThemeFont;
    readonly cs: ThemeFont;
    readonly fonts: readonly SupplementalFont[];
}

/**
 * 主题字体方案（`<a:fontScheme>`，ECMA-376 Part 1 §20.1.4.1.18 `CT_FontScheme`）。
 * @public
 */
export interface ThemeFontScheme {
    readonly name: string;
    readonly majorFont: FontCollection;
    readonly minorFont: FontCollection;
}

/**
 * 主题效果样式（ECMA-376 Part 1 §20.1.4.1.11）。效果图内容可通过 `ThemePart.xmlDocument()` 查看。
 * @public
 */
export type ThemeEffectStyle = {
    readonly scene3d: DrawingScene3D | undefined;
    readonly sp3d: DrawingShape3D | undefined;
} & (
    | { readonly type: 'effectLst'; readonly effectLst: DrawingEffectList }
    | { readonly type: 'effectDag' }
);

/**
 * 主题样式矩阵（`<a:fmtScheme>`，ECMA-376 Part 1 §20.1.4.1.14 `CT_StyleMatrix`）。
 * 列表按文档顺序保留，效果图内容可通过 `ThemePart.xmlDocument()` 无损读取。
 * @public
 */
export interface ThemeFormatScheme {
    readonly name: string | undefined;
    readonly fillStyleLst: readonly DrawingFill[];
    readonly lnStyleLst: readonly DrawingLineProperties[];
    /** 按文件顺序保留所有效果样式，包括空效果列表。 */
    readonly effectStyleLst: readonly ThemeEffectStyle[];
    readonly bgFillStyleLst: readonly DrawingFill[];
}

/**
 * 主题核心元素（`<a:themeElements>`，ECMA-376 Part 1 §20.1.6.10 `CT_BaseStyles`）。
 * @public
 */
export interface ThemeElements {
    readonly clrScheme: ColorScheme;
    readonly fontScheme: ThemeFontScheme;
    readonly fmtScheme: ThemeFormatScheme;
}

/**
 * 附加配色方案的颜色映射（`<a:clrMap>`，ECMA-376 Part 1 §20.1.6.3 `CT_ColorMapping`）。
 * @public
 */
export interface ColorMapping {
    readonly bg1: ColorSchemeIndex;
    readonly tx1: ColorSchemeIndex;
    readonly bg2: ColorSchemeIndex;
    readonly tx2: ColorSchemeIndex;
    readonly accent1: ColorSchemeIndex;
    readonly accent2: ColorSchemeIndex;
    readonly accent3: ColorSchemeIndex;
    readonly accent4: ColorSchemeIndex;
    readonly accent5: ColorSchemeIndex;
    readonly accent6: ColorSchemeIndex;
    readonly hlink: ColorSchemeIndex;
    readonly folHlink: ColorSchemeIndex;
}

/**
 * 附加配色方案条目（`<a:extraClrScheme>`，ECMA-376 Part 1 §20.1.6.4 `CT_ColorSchemeAndMapping`）。
 * @public
 */
export interface ExtraColorScheme {
    readonly clrScheme: ColorScheme;
    readonly clrMap: ColorMapping | undefined;
}

/**
 * 主题自定义颜色条目（`<a:custClr>`，ECMA-376 Part 1 §20.1.4.1.8 `CT_CustomColor`）。
 * @public
 */
export interface CustomColor {
    readonly name: string | undefined;
    readonly color: DrawingColor;
}

/**
 * DrawingML 主题 Part（`xl/theme/theme*.xml`，ECMA-376 Part 1 §20.1.6.9 `CT_OfficeStyleSheet`）的 1:1 忠实只读模型。
 * @public
 */
export interface ThemePart extends DrawingMlPartModel {
    readonly name: string | undefined;
    readonly themeElements: ThemeElements;
    readonly objectDefaults: ThemeObjectDefaults | undefined;
    readonly extraClrSchemeLst: readonly ExtraColorScheme[];
    readonly custClrLst: readonly CustomColor[];
    readonly extLst: readonly ThemeExtension[];
}

/**
 * 主题覆盖部件（`a:themeOverride`，ECMA-376 Part 1 §14.2.8、§20.1.6.12）。
 * 仅保留当前部件声明的方案，不从基础主题补全。
 * @public
 */
export interface ThemeOverridePart extends DrawingMlPartModel {
    readonly clrScheme: ColorScheme | undefined;
    readonly fontScheme: ThemeFontScheme | undefined;
    readonly fmtScheme: ThemeFormatScheme | undefined;
}

const COLOR_SCHEME_SLOTS: readonly ColorSchemeIndex[] = [
    'dk1',
    'lt1',
    'dk2',
    'lt2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
];

const COLOR_SCHEME_INDEX_SET = new Set<string>(COLOR_SCHEME_SLOTS);
const THEME_CHILD_ORDER = new Map<string, number>([
    ['themeElements', 0],
    ['objectDefaults', 1],
    ['extraClrSchemeLst', 2],
    ['custClrLst', 3],
    ['extLst', 4],
]);

const STYLE_LIST_ORDER = ['fillStyleLst', 'lnStyleLst', 'effectStyleLst', 'bgFillStyleLst'];

/**
 * 流式解析 DrawingML 主题 Part（`theme*.xml`）为忠实的 {@link ThemePart}。
 * @public
 */
export function parseThemePart(part: Part): ThemePart {
    const bytes = part.bytes();
    const partPath = part.path;

    let name: string | undefined;
    let themeElements: ThemeElements | undefined;
    const ctx = new PartParseContext(partPath);
    let objectDefaults: ThemeObjectDefaults | undefined;
    let extraClrSchemeLst: readonly ExtraColorScheme[] = [];
    let custClrLst: readonly CustomColor[] = [];
    let extLst: readonly ThemeExtension[] = [];

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (root.name !== 'theme' || !isDrawingMlMainNs(root.namespace)) {
                throw new DrawingMlError(
                    'INVALID_THEME',
                    `Expected root element <a:theme> in DrawingML Main namespace in ${partPath}`,
                    { path: partPath },
                );
            }
            const dmlNs = root.namespace;
            name = root.attr('name');
            let lastOrder = -1;

            r.readChildren((child) => {
                if (child.namespace !== dmlNs) {
                    return;
                }
                const order = THEME_CHILD_ORDER.get(child.name);
                if (order === undefined) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected element <a:${child.name}> in <a:theme> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (order === lastOrder) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Duplicate <a:${child.name}> element in <a:theme> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (order < lastOrder) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Invalid element order for <a:${child.name}> in <a:theme> in ${partPath}`,
                        { path: partPath },
                    );
                }
                lastOrder = order;

                switch (child.name) {
                    case 'themeElements':
                        themeElements = readThemeElements(r, dmlNs, partPath);
                        return;
                    case 'objectDefaults':
                        objectDefaults = readThemeObjectDefaults(r, dmlNs, ctx);
                        return;
                    case 'extLst':
                        extLst = readThemeExtLst(r, dmlNs, partPath);
                        return;
                    case 'extraClrSchemeLst':
                        extraClrSchemeLst = readExtraClrSchemeLst(r, dmlNs, partPath);
                        return;
                    case 'custClrLst':
                        custClrLst = readCustClrLst(r, dmlNs, partPath);
                        return;
                }
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new DrawingMlError('INVALID_THEME', `Invalid theme XML: ${err.message}`, {
                path: partPath,
                cause: err,
            });
        }
        throw err;
    }

    if (themeElements === undefined) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `Missing required <a:themeElements> in <a:theme> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()),
        name,
        themeElements,
        objectDefaults,
        extraClrSchemeLst,
        custClrLst,
        extLst,
    };
}

const OVERRIDE_SCHEMES = ['clrScheme', 'fontScheme', 'fmtScheme'];

/** 读取 Strict 或 Transitional 主题覆盖部件。 @public */
export function parseThemeOverridePart(part: Part): ThemeOverridePart {
    const bytes = part.bytes();
    const path = part.path;
    let clrScheme: ColorScheme | undefined;
    let fontScheme: ThemeFontScheme | undefined;
    let fmtScheme: ThemeFormatScheme | undefined;
    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (root.name !== 'themeOverride' || !isDrawingMlMainNs(root.namespace)) {
                throw new DrawingMlError(
                    'INVALID_THEME',
                    `Expected root element <a:themeOverride> in DrawingML Main namespace in ${path}`,
                    { path },
                );
            }
            const ns = root.namespace;
            let last = -1;
            r.readChildren((child) => {
                if (child.namespace !== ns) return;
                const order = OVERRIDE_SCHEMES.indexOf(child.name);
                if (order <= last) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected or out-of-order <a:${child.name}> in <a:themeOverride> in ${path}`,
                        { path },
                    );
                }
                last = order;
                switch (child.name) {
                    case 'clrScheme':
                        clrScheme = readColorScheme(r, child, ns, path);
                        return;
                    case 'fontScheme':
                        fontScheme = readFontScheme(r, child, ns, path);
                        return;
                    case 'fmtScheme':
                        fmtScheme = readFmtScheme(r, child, ns, path);
                        return;
                }
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new DrawingMlError(
                'INVALID_THEME',
                `Invalid theme override XML: ${err.message}`,
                { path, cause: err },
            );
        }
        throw err;
    }
    return { ...createDrawingMlPartBase(part, bytes), clrScheme, fontScheme, fmtScheme };
}

function readThemeElements(r: XmlReader, dmlNs: string, partPath: string): ThemeElements {
    let clrScheme: ColorScheme | undefined;
    let fontScheme: ThemeFontScheme | undefined;
    let fmtScheme: ThemeFormatScheme | undefined;
    // 0: initial, 1: clrScheme, 2: fontScheme, 3: fmtScheme, 4: extLst
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        switch (child.name) {
            case 'clrScheme':
                if (stage !== 0) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected or out-of-order <a:clrScheme> in <a:themeElements> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                clrScheme = readColorScheme(r, child, dmlNs, partPath);
                return;
            case 'fontScheme':
                if (stage !== 1) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected or out-of-order <a:fontScheme> in <a:themeElements> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                fontScheme = readFontScheme(r, child, dmlNs, partPath);
                return;
            case 'fmtScheme':
                if (stage !== 2) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected or out-of-order <a:fmtScheme> in <a:themeElements> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                fmtScheme = readFmtScheme(r, child, dmlNs, partPath);
                return;
            case 'extLst':
                if (stage !== 3) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected or out-of-order <a:extLst> in <a:themeElements> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 4;
                return;
            default:
                throw new DrawingMlError(
                    'INVALID_THEME',
                    `Unexpected element <a:${child.name}> in <a:themeElements> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    if (clrScheme === undefined || fontScheme === undefined || fmtScheme === undefined) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `<a:themeElements> requires <a:clrScheme>, <a:fontScheme>, and <a:fmtScheme> in ${partPath}`,
            { path: partPath },
        );
    }

    return { clrScheme, fontScheme, fmtScheme };
}

function readColorScheme(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    partPath: string,
): ColorScheme {
    const name = tag.attr('name');
    if (name === undefined) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `Missing required name attribute on <a:clrScheme> in ${partPath}`,
            { path: partPath },
        );
    }

    const colors = new Map<ColorSchemeIndex, DrawingColor>();
    let slotIdx = 0;
    let sawExtLst = false;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        const expectedSlot = COLOR_SCHEME_SLOTS[slotIdx];
        if (expectedSlot !== undefined && child.name === expectedSlot) {
            colors.set(
                expectedSlot,
                readDrawingColor(r, dmlNs, `a:${expectedSlot}`, 'INVALID_THEME', partPath),
            );
            slotIdx++;
            return;
        }
        if (child.name === 'extLst' && slotIdx === COLOR_SCHEME_SLOTS.length && !sawExtLst) {
            sawExtLst = true;
            return;
        }
        throw new DrawingMlError(
            'INVALID_THEME',
            `Unexpected or out-of-order element <a:${child.name}> in <a:clrScheme> in ${partPath}`,
            { path: partPath },
        );
    });

    if (slotIdx !== COLOR_SCHEME_SLOTS.length) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `Incomplete <a:clrScheme>: missing <a:${COLOR_SCHEME_SLOTS[slotIdx]}> in ${partPath}`,
            { path: partPath },
        );
    }

    const requireSlot = (slot: ColorSchemeIndex): DrawingColor => {
        const c = colors.get(slot);
        if (c === undefined) {
            throw new DrawingMlError(
                'INVALID_THEME',
                `Incomplete <a:clrScheme>: missing <a:${slot}> in ${partPath}`,
                { path: partPath },
            );
        }
        return c;
    };

    return {
        name,
        dk1: requireSlot('dk1'),
        lt1: requireSlot('lt1'),
        dk2: requireSlot('dk2'),
        lt2: requireSlot('lt2'),
        accent1: requireSlot('accent1'),
        accent2: requireSlot('accent2'),
        accent3: requireSlot('accent3'),
        accent4: requireSlot('accent4'),
        accent5: requireSlot('accent5'),
        accent6: requireSlot('accent6'),
        hlink: requireSlot('hlink'),
        folHlink: requireSlot('folHlink'),
    };
}

function readFontScheme(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    partPath: string,
): ThemeFontScheme {
    const name = tag.attr('name');
    if (name === undefined) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `Missing required name attribute on <a:fontScheme> in ${partPath}`,
            { path: partPath },
        );
    }

    let majorFont: FontCollection | undefined;
    let minorFont: FontCollection | undefined;
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        switch (child.name) {
            case 'majorFont':
                if (stage !== 0) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected <a:majorFont> in <a:fontScheme> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                majorFont = readFontCollection(r, dmlNs, 'majorFont', partPath);
                return;
            case 'minorFont':
                if (stage !== 1) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected <a:minorFont> in <a:fontScheme> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                minorFont = readFontCollection(r, dmlNs, 'minorFont', partPath);
                return;
            case 'extLst':
                if (stage !== 2) {
                    throw new DrawingMlError(
                        'INVALID_THEME',
                        `Unexpected <a:extLst> in <a:fontScheme> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                return;
            default:
                throw new DrawingMlError(
                    'INVALID_THEME',
                    `Unexpected element <a:${child.name}> in <a:fontScheme> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    if (majorFont === undefined || minorFont === undefined) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `<a:fontScheme> requires <a:majorFont> and <a:minorFont> in ${partPath}`,
            { path: partPath },
        );
    }

    return { name, majorFont, minorFont };
}

export function readFontCollection(
    r: XmlReader,
    dmlNs: string,
    parentName: string,
    partPath: string,
    errorCode: DrawingMlErrorCode = 'INVALID_THEME',
    readExtensions?: () => void,
): FontCollection {
    let latin: ThemeFont | undefined;
    let ea: ThemeFont | undefined;
    let cs: ThemeFont | undefined;
    const fonts: SupplementalFont[] = [];
    // 0: initial, 1: latin, 2: ea, 3: cs/font*, 4: extLst
    let stage = 0;

    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        switch (child.name) {
            case 'latin':
                if (stage !== 0) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected <a:latin> in <a:${parentName}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 1;
                latin = readDrawingTextFontAttributes(child, errorCode, partPath);
                return;
            case 'ea':
                if (stage !== 1) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected <a:ea> in <a:${parentName}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 2;
                ea = readDrawingTextFontAttributes(child, errorCode, partPath);
                return;
            case 'cs':
                if (stage !== 2) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected <a:cs> in <a:${parentName}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 3;
                cs = readDrawingTextFontAttributes(child, errorCode, partPath);
                return;
            case 'font':
                if (stage !== 3) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected <a:font> in <a:${parentName}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                fonts.push(readSupplementalFont(child, partPath, errorCode));
                return;
            case 'extLst':
                if (stage !== 3) {
                    throw new DrawingMlError(
                        errorCode,
                        `Unexpected <a:extLst> in <a:${parentName}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                stage = 4;
                readExtensions?.();
                return;
            default:
                throw new DrawingMlError(
                    errorCode,
                    `Unexpected element <a:${child.name}> in <a:${parentName}> in ${partPath}`,
                    { path: partPath },
                );
        }
    });

    if (latin === undefined || ea === undefined || cs === undefined) {
        throw new DrawingMlError(
            errorCode,
            `<a:${parentName}> requires <a:latin>, <a:ea>, and <a:cs> in ${partPath}`,
            { path: partPath },
        );
    }

    return { latin, ea, cs, fonts };
}

function readSupplementalFont(
    tag: XmlStartTag,
    partPath: string,
    errorCode: DrawingMlErrorCode,
): SupplementalFont {
    const script = tag.attr('script');
    const typeface = tag.attr('typeface');
    if (script === undefined || typeface === undefined) {
        throw new DrawingMlError(
            errorCode,
            `Missing required script/typeface attribute on <a:font> in ${partPath}`,
            { path: partPath },
        );
    }
    return { script, typeface };
}

function readFmtScheme(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    partPath: string,
): ThemeFormatScheme {
    const name = tag.attr('name');
    const fillStyleLst: DrawingFill[] = [];
    const lnStyleLst: DrawingLineProperties[] = [];
    const effectStyleLst: ThemeEffectStyle[] = [];
    const bgFillStyleLst: DrawingFill[] = [];
    let index = 0;
    r.readChildren((list) => {
        if (list.namespace !== dmlNs) return;
        if (list.name !== STYLE_LIST_ORDER[index]) {
            throw new DrawingMlError(
                'INVALID_THEME',
                `Unexpected or out-of-order <a:${list.name}> in <a:fmtScheme> in ${partPath}`,
                { path: partPath },
            );
        }
        index++;

        let count = 0;
        r.readChildren((item) => {
            if (item.namespace !== dmlNs) return;
            if (list.name === 'fillStyleLst' || list.name === 'bgFillStyleLst') {
                const fills = list.name === 'fillStyleLst' ? fillStyleLst : bgFillStyleLst;
                fills.push(readDrawingFill(r, item, dmlNs, 'INVALID_THEME', partPath));
            } else if (list.name === 'lnStyleLst' && item.name === 'ln') {
                lnStyleLst.push(
                    readDrawingLineProperties(r, item, dmlNs, 'INVALID_THEME', partPath),
                );
            } else if (list.name === 'effectStyleLst' && item.name === 'effectStyle') {
                effectStyleLst.push(readEffectStyle(r, dmlNs, partPath));
            } else {
                throw new DrawingMlError(
                    'INVALID_THEME',
                    `Unexpected element <a:${item.name}> in <a:${list.name}> in ${partPath}`,
                    { path: partPath },
                );
            }
            count++;
        });
        if (count < 3) {
            throw new DrawingMlError(
                'INVALID_THEME',
                `<a:${list.name}> requires at least 3 style items (got ${count}) in ${partPath}`,
                { path: partPath },
            );
        }
    });
    if (index !== STYLE_LIST_ORDER.length) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `<a:fmtScheme> requires fillStyleLst, lnStyleLst, effectStyleLst, and bgFillStyleLst in ${partPath}`,
            { path: partPath },
        );
    }

    return { name, fillStyleLst, lnStyleLst, effectStyleLst, bgFillStyleLst };
}

function readEffectStyle(r: XmlReader, dmlNs: string, partPath: string): ThemeEffectStyle {
    let style: ThemeEffectStyle | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (!style && child.name === 'effectLst') {
            style = {
                type: 'effectLst',
                scene3d: undefined,
                sp3d: undefined,
                effectLst: readDrawingEffectList(r, dmlNs, 'INVALID_THEME', partPath),
            };
        } else if (!style && child.name === 'effectDag') {
            style = { type: 'effectDag', scene3d: undefined, sp3d: undefined };
        } else if (style && child.name === 'scene3d' && !style.scene3d && !style.sp3d) {
            style = { ...style, scene3d: readDrawingScene3D(r, dmlNs, 'INVALID_THEME', partPath) };
        } else if (style && child.name === 'sp3d' && !style.sp3d) {
            style = {
                ...style,
                sp3d: readDrawingShape3D(r, child, dmlNs, 'INVALID_THEME', partPath),
            };
        } else {
            throw new DrawingMlError(
                'INVALID_THEME',
                `Unexpected <a:${child.name}> in <a:effectStyle> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    if (!style) {
        throw new DrawingMlError(
            'INVALID_THEME',
            `<a:effectStyle> requires <a:effectLst> or <a:effectDag> in ${partPath}`,
            { path: partPath },
        );
    }
    return style;
}

function readExtraClrSchemeLst(
    r: XmlReader,
    dmlNs: string,
    partPath: string,
): readonly ExtraColorScheme[] {
    const out: ExtraColorScheme[] = [];
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name !== 'extraClrScheme') {
            throw new DrawingMlError(
                'INVALID_THEME',
                `Unexpected element <a:${child.name}> in <a:extraClrSchemeLst> in ${partPath}`,
                { path: partPath },
            );
        }
        let clrScheme: ColorScheme | undefined;
        let clrMap: ColorMapping | undefined;
        let stage = 0;
        r.readChildren((sub) => {
            if (sub.namespace !== dmlNs) {
                return;
            }
            if (sub.name === 'clrScheme' && stage === 0) {
                stage = 1;
                clrScheme = readColorScheme(r, sub, dmlNs, partPath);
                return;
            }
            if (sub.name === 'clrMap' && stage === 1) {
                stage = 2;
                clrMap = readColorMapping(sub, 'INVALID_THEME', '<a:clrMap>', partPath);
                return;
            }
            throw new DrawingMlError(
                'INVALID_THEME',
                `Unexpected or out-of-order <a:${sub.name}> in <a:extraClrScheme> in ${partPath}`,
                { path: partPath },
            );
        });
        if (clrScheme === undefined) {
            throw new DrawingMlError(
                'INVALID_THEME',
                `<a:extraClrScheme> requires <a:clrScheme> in ${partPath}`,
                { path: partPath },
            );
        }
        out.push({ clrScheme, clrMap });
    });
    return out;
}

/** 读取 `a:CT_ColorMapping` 的 12 个必填色彩映射槽位（供 `<a:clrMap>` 与 `<c:clrMapOvr>` 复用）。 */
export function readColorMapping(
    tag: XmlStartTag,
    errorCode: 'INVALID_THEME' | 'INVALID_CHART',
    elementName: string,
    partPath: string,
): ColorMapping {
    const readSlot = (attrName: string): ColorSchemeIndex => {
        const raw = tag.attr(attrName);
        if (raw === undefined) {
            throw new DrawingMlError(
                errorCode,
                `Missing required ${attrName} attribute on ${elementName} in ${partPath}`,
                { path: partPath },
            );
        }
        const trimmed = trimXmlWs(raw);
        if (!COLOR_SCHEME_INDEX_SET.has(trimmed)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid ColorSchemeIndex ${JSON.stringify(raw)} on ${elementName} ${attrName} in ${partPath}`,
                { path: partPath },
            );
        }
        return trimmed as ColorSchemeIndex;
    };

    return {
        bg1: readSlot('bg1'),
        tx1: readSlot('tx1'),
        bg2: readSlot('bg2'),
        tx2: readSlot('tx2'),
        accent1: readSlot('accent1'),
        accent2: readSlot('accent2'),
        accent3: readSlot('accent3'),
        accent4: readSlot('accent4'),
        accent5: readSlot('accent5'),
        accent6: readSlot('accent6'),
        hlink: readSlot('hlink'),
        folHlink: readSlot('folHlink'),
    };
}

function readCustClrLst(r: XmlReader, dmlNs: string, partPath: string): readonly CustomColor[] {
    const out: CustomColor[] = [];
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) {
            return;
        }
        if (child.name !== 'custClr') {
            throw new DrawingMlError(
                'INVALID_THEME',
                `Unexpected element <a:${child.name}> in <a:custClrLst> in ${partPath}`,
                { path: partPath },
            );
        }
        const name = child.attr('name');
        const color = readDrawingColor(r, dmlNs, 'a:custClr', 'INVALID_THEME', partPath);
        out.push({ name, color });
    });
    return out;
}
