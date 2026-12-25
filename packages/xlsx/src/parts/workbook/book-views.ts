import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readWithExtLst } from '../shared/ext-lst.js';
import { readRevisionUid } from '../shared/revision-uid.js';

/**
 * 工作簿窗口可见状态枚举（`ST_Visibility`，ECMA-376 Part 1 §18.18.89）。
 * @public
 */
export type WorkbookVisibility = 'visible' | 'hidden' | 'veryHidden';

/**
 * 工作簿窗口视图定义（对应 `<workbookView>`，ECMA-376 Part 1 §18.2.30）。
 * @public
 */
export interface WorkbookView {
    /** 当前视图声明的 `xr2:uid`。 */
    readonly uid: string | undefined;
    readonly visibility: WorkbookVisibility | undefined;
    readonly minimized: boolean | undefined;
    readonly showHorizontalScroll: boolean | undefined;
    readonly showVerticalScroll: boolean | undefined;
    readonly showSheetTabs: boolean | undefined;
    readonly xWindow: number | undefined;
    readonly yWindow: number | undefined;
    readonly windowWidth: number | undefined;
    readonly windowHeight: number | undefined;
    /** 无符号整数。非标准无符号小数返回 undefined，原文见工作簿 Part 的 INVALID_VALUE 诊断。 */
    readonly tabRatio: number | undefined;
    readonly firstSheet: number | undefined;
    /** 非标准的 -1 返回 undefined，原文见工作簿 Part 的 INVALID_VALUE 诊断。 */
    readonly activeTab: number | undefined;
    readonly autoFilterDateGrouping: boolean | undefined;
    readonly extLst: readonly UnknownExtension[];
}

const VISIBILITIES = new Set<string>(['visible', 'hidden', 'veryHidden']);

/**
 * 流式读取 `<bookViews>` 容器节点下的全部 `<workbookView>` 子元素。
 */
export function readBookViews(r: XmlReader, ctx: PartParseContext): readonly WorkbookView[] {
    const partPath = ctx.path;
    const views: WorkbookView[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'workbookView')) {
            return;
        }
        views.push(readWorkbookView(r, child, ctx));
    });
    if (views.length === 0) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `<bookViews> requires at least one <workbookView> child in ${partPath}`,
            { path: partPath },
        );
    }
    return views;
}

function readWorkbookView(r: XmlReader, tag: XmlStartTag, ctx: PartParseContext): WorkbookView {
    const partPath = ctx.path;
    const rawVis = tag.attr('visibility');
    let visibility: WorkbookVisibility | undefined;
    if (rawVis !== undefined) {
        if (!VISIBILITIES.has(rawVis)) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid visibility ${JSON.stringify(rawVis)} on <workbookView> in ${partPath}`,
                { path: partPath },
            );
        }
        visibility = rawVis as WorkbookVisibility;
    }

    return {
        uid: readRevisionUid(tag, partPath, 'INVALID_WORKBOOK'),
        visibility,
        minimized: parseOptionalBool(tag.attr('minimized'), 'minimized', partPath),
        showHorizontalScroll: parseOptionalBool(
            tag.attr('showHorizontalScroll'),
            'showHorizontalScroll',
            partPath,
        ),
        showVerticalScroll: parseOptionalBool(
            tag.attr('showVerticalScroll'),
            'showVerticalScroll',
            partPath,
        ),
        showSheetTabs: parseOptionalBool(tag.attr('showSheetTabs'), 'showSheetTabs', partPath),
        xWindow: parseOptionalInt(tag.attr('xWindow'), 'xWindow', partPath),
        yWindow: parseOptionalInt(tag.attr('yWindow'), 'yWindow', partPath),
        windowWidth: parseOptionalUint(tag.attr('windowWidth'), 'windowWidth', partPath),
        windowHeight: parseOptionalUint(tag.attr('windowHeight'), 'windowHeight', partPath),
        tabRatio: parseTabRatio(tag.attr('tabRatio'), ctx),
        firstSheet: parseOptionalUint(tag.attr('firstSheet'), 'firstSheet', partPath),
        activeTab: parseActiveTab(tag.attr('activeTab'), ctx),
        autoFilterDateGrouping: parseOptionalBool(
            tag.attr('autoFilterDateGrouping'),
            'autoFilterDateGrouping',
            partPath,
        ),
        extLst: readWithExtLst(r, partPath, 'INVALID_WORKBOOK', tag),
    };
}

function parseActiveTab(rawValue: string | undefined, ctx: PartParseContext): number | undefined {
    if (rawValue === '-1') {
        ctx.warn('INVALID_VALUE', 'Expected unsignedInt for activeTab on <workbookView>', {
            element: 'workbookView',
            attribute: 'activeTab',
            rawValue,
        });
        return undefined;
    }
    return parseOptionalUint(rawValue, 'activeTab', ctx.path);
}

function parseTabRatio(rawValue: string | undefined, ctx: PartParseContext): number | undefined {
    if (rawValue !== undefined && /^\d+\.\d+$/.test(rawValue)) {
        ctx.warn('INVALID_VALUE', 'Expected unsignedInt for tabRatio on <workbookView>', {
            element: 'workbookView',
            attribute: 'tabRatio',
            rawValue,
        });
        return undefined;
    }
    return parseOptionalUint(rawValue, 'tabRatio', ctx.path);
}

function parseOptionalInt(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseSignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <workbookView> in ${partPath}`,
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
            'INVALID_WORKBOOK',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <workbookView> in ${partPath}`,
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
            'INVALID_WORKBOOK',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <workbookView> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
