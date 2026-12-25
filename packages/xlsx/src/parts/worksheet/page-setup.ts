import type { XmlStartTag } from '@ooxml-inspector/xml';

import { getRelTagAttr } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 页面打印顺序枚举（`ST_PageOrder`，ECMA-376 Part 1 §18.18.51）。
 * @public
 */
export type PageOrder = 'downThenOver' | 'overThenDown';

/**
 * 页面方向枚举（`ST_Orientation`，ECMA-376 Part 1 §18.18.50）。
 * @public
 */
export type PageOrientation = 'default' | 'portrait' | 'landscape';

/**
 * 批注打印方式枚举（`ST_CellComments`，ECMA-376 Part 1 §18.18.5）。
 * @public
 */
export type CellCommentsPrint = 'none' | 'asDisplayed' | 'atEnd';

/**
 * 错误值打印方式枚举（`ST_PrintError`，ECMA-376 Part 1 §18.18.60）。
 * @public
 */
export type PrintError = 'displayed' | 'blank' | 'dash' | 'NA';

/**
 * 页边距定义（对应 `<pageMargins>`，ECMA-376 Part 1 §18.3.1.62，单位英寸）。
 * @public
 */
export interface PageMargins {
    readonly left: number;
    readonly right: number;
    readonly top: number;
    readonly bottom: number;
    readonly header: number;
    readonly footer: number;
}

/**
 * 页面设置定义（对应 `<pageSetup>`，ECMA-376 Part 1 §18.3.1.63）。
 * @public
 */
export interface PageSetup {
    readonly paperSize: number | undefined;
    readonly paperHeight: string | undefined;
    readonly paperWidth: string | undefined;
    readonly scale: number | undefined;
    /** 工作表根级页面设置中的 -1 返回 undefined，原文见工作表 Part 的 INVALID_VALUE 诊断。 */
    readonly firstPageNumber: number | undefined;
    readonly fitToWidth: number | undefined;
    readonly fitToHeight: number | undefined;
    readonly pageOrder: PageOrder | undefined;
    readonly orientation: PageOrientation | undefined;
    readonly usePrinterDefaults: boolean | undefined;
    readonly blackAndWhite: boolean | undefined;
    readonly draft: boolean | undefined;
    readonly cellComments: CellCommentsPrint | undefined;
    readonly useFirstPageNumber: boolean | undefined;
    readonly errors: PrintError | undefined;
    readonly horizontalDpi: number | undefined;
    readonly verticalDpi: number | undefined;
    readonly copies: number | undefined;
    readonly rId: string | undefined;
}

const PAGE_ORDERS = new Set<string>(['downThenOver', 'overThenDown']);
const PAGE_ORIENTATIONS = new Set<string>(['default', 'portrait', 'landscape']);
const CELL_COMMENTS_PRINTS = new Set<string>(['none', 'asDisplayed', 'atEnd']);
const PRINT_ERRORS = new Set<string>(['displayed', 'blank', 'dash', 'NA']);
const POSITIVE_UNIVERSAL_MEASURE_PATTERN = /^[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)$/;

/**
 * 读取 `<pageMargins>` 节点（6 个边距属性在 XSD 中均为必填）。
 */
export function readPageMargins(tag: XmlStartTag, partPath: string): PageMargins {
    return {
        left: parseRequiredDouble(tag.attr('left'), 'left', partPath),
        right: parseRequiredDouble(tag.attr('right'), 'right', partPath),
        top: parseRequiredDouble(tag.attr('top'), 'top', partPath),
        bottom: parseRequiredDouble(tag.attr('bottom'), 'bottom', partPath),
        header: parseRequiredDouble(tag.attr('header'), 'header', partPath),
        footer: parseRequiredDouble(tag.attr('footer'), 'footer', partPath),
    };
}

/**
 * 读取 `<pageSetup>` 节点属性。
 */
export function readPageSetup(
    tag: XmlStartTag,
    partPath: string,
    ctx?: PartParseContext,
): PageSetup {
    // 仅工作表直接子元素传入诊断上下文，自定义视图没有相同的往返证据。
    const rawValue = tag.attr('firstPageNumber');
    const skipFirstPageNumber = ctx !== undefined && rawValue === '-1';
    if (skipFirstPageNumber) {
        ctx.warn('INVALID_VALUE', 'Expected unsignedInt for firstPageNumber on <pageSetup>', {
            element: 'pageSetup',
            attribute: 'firstPageNumber',
            rawValue,
        });
    }
    return {
        paperSize: parseOptionalUint(tag.attr('paperSize'), 'paperSize', partPath),
        paperHeight: parseOptionalPositiveMeasure(tag.attr('paperHeight'), 'paperHeight', partPath),
        paperWidth: parseOptionalPositiveMeasure(tag.attr('paperWidth'), 'paperWidth', partPath),
        scale: parseOptionalUint(tag.attr('scale'), 'scale', partPath),
        firstPageNumber: skipFirstPageNumber
            ? undefined
            : parseOptionalUint(rawValue, 'firstPageNumber', partPath),
        fitToWidth: parseOptionalUint(tag.attr('fitToWidth'), 'fitToWidth', partPath),
        fitToHeight: parseOptionalUint(tag.attr('fitToHeight'), 'fitToHeight', partPath),
        pageOrder: parseOptionalEnum<PageOrder>(
            tag.attr('pageOrder'),
            PAGE_ORDERS,
            'pageOrder',
            partPath,
        ),
        orientation: parseOptionalEnum<PageOrientation>(
            tag.attr('orientation'),
            PAGE_ORIENTATIONS,
            'orientation',
            partPath,
        ),
        usePrinterDefaults: parseOptionalBool(
            tag.attr('usePrinterDefaults'),
            'usePrinterDefaults',
            partPath,
        ),
        blackAndWhite: parseOptionalBool(tag.attr('blackAndWhite'), 'blackAndWhite', partPath),
        draft: parseOptionalBool(tag.attr('draft'), 'draft', partPath),
        cellComments: parseOptionalEnum<CellCommentsPrint>(
            tag.attr('cellComments'),
            CELL_COMMENTS_PRINTS,
            'cellComments',
            partPath,
        ),
        useFirstPageNumber: parseOptionalBool(
            tag.attr('useFirstPageNumber'),
            'useFirstPageNumber',
            partPath,
        ),
        errors: parseOptionalEnum<PrintError>(tag.attr('errors'), PRINT_ERRORS, 'errors', partPath),
        horizontalDpi: parseOptionalUint(tag.attr('horizontalDpi'), 'horizontalDpi', partPath),
        verticalDpi: parseOptionalUint(tag.attr('verticalDpi'), 'verticalDpi', partPath),
        copies: parseOptionalUint(tag.attr('copies'), 'copies', partPath),
        rId: getRelTagAttr(tag, 'id'),
    };
}

function parseRequiredDouble(raw: string | undefined, attrName: string, partPath: string): number {
    const parsed = raw !== undefined ? parseXmlDouble(raw) : undefined;
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid or missing ${attrName} ${JSON.stringify(raw)} on <pageMargins> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalUint(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <pageSetup> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <pageSetup> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalPositiveMeasure(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): string | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!POSITIVE_UNIVERSAL_MEASURE_PATTERN.test(raw)) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <pageSetup> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw;
}

function parseOptionalEnum<T extends string>(
    raw: string | undefined,
    allowed: ReadonlySet<string>,
    attrName: string,
    partPath: string,
): T | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (!allowed.has(raw)) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <pageSetup> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw as T;
}
