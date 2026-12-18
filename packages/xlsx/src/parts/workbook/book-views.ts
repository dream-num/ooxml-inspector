import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { parseSignedInt, parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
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
    readonly tabRatio: number | undefined;
    readonly firstSheet: number | undefined;
    readonly activeTab: number | undefined;
    readonly autoFilterDateGrouping: boolean | undefined;
}

const VISIBILITIES = new Set<string>(['visible', 'hidden', 'veryHidden']);

/**
 * 流式读取 `<bookViews>` 容器节点下的全部 `<workbookView>` 子元素。
 */
export function readBookViews(r: XmlReader, partPath: string): readonly WorkbookView[] {
    const views: WorkbookView[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'workbookView')) {
            return;
        }
        views.push(readWorkbookView(child, partPath));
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

function readWorkbookView(tag: XmlStartTag, partPath: string): WorkbookView {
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
        tabRatio: parseOptionalUint(tag.attr('tabRatio'), 'tabRatio', partPath),
        firstSheet: parseOptionalUint(tag.attr('firstSheet'), 'firstSheet', partPath),
        activeTab: parseOptionalUint(tag.attr('activeTab'), 'activeTab', partPath),
        autoFilterDateGrouping: parseOptionalBool(
            tag.attr('autoFilterDateGrouping'),
            'autoFilterDateGrouping',
            partPath,
        ),
    };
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
