import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readStyleColor } from '../styles/color.js';
import type { StyleColor } from '../styles/color.js';

/**
 * 工作表大纲属性（对应 `<outlinePr>`，ECMA-376 Part 1 §18.3.1.61）。
 * @public
 */
export interface OutlinePr {
    readonly applyStyles: boolean | undefined;
    readonly summaryBelow: boolean | undefined;
    readonly summaryRight: boolean | undefined;
    readonly showOutlineSymbols: boolean | undefined;
}

/**
 * 工作表页面缩放属性（对应 `<pageSetUpPr>`，ECMA-376 Part 1 §18.3.1.65）。
 * @public
 */
export interface PageSetUpPr {
    readonly autoPageBreaks: boolean | undefined;
    readonly fitToPage: boolean | undefined;
}

/**
 * 工作表属性容器（对应 `<sheetPr>`，ECMA-376 Part 1 §18.3.1.82）。
 * @public
 */
export interface SheetPr {
    readonly syncHorizontal: boolean | undefined;
    readonly syncVertical: boolean | undefined;
    readonly syncRef: string | undefined;
    readonly transitionEvaluation: boolean | undefined;
    readonly transitionEntry: boolean | undefined;
    readonly published: boolean | undefined;
    readonly codeName: string | undefined;
    readonly filterMode: boolean | undefined;
    readonly enableFormatConditionsCalculation: boolean | undefined;
    readonly tabColor: StyleColor | undefined;
    readonly outlinePr: OutlinePr | undefined;
    readonly pageSetUpPr: PageSetUpPr | undefined;
}

const SHEET_PR_CHILD_ORDER = new Map<string, number>([
    ['tabColor', 0],
    ['outlinePr', 1],
    ['pageSetUpPr', 2],
]);

/**
 * 流式读取 `<sheetPr>` 节点及其标准子元素。
 */
export function readSheetPr(r: XmlReader, tag: XmlStartTag, partPath: string): SheetPr {
    let tabColor: StyleColor | undefined;
    let outlinePr: OutlinePr | undefined;
    let pageSetUpPr: PageSetUpPr | undefined;
    let lastOrder = -1;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        const order = SHEET_PR_CHILD_ORDER.get(child.name);
        if (order !== undefined) {
            if (order === lastOrder) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Duplicate <${child.name}> inside <sheetPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (order < lastOrder) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Invalid element order for <${child.name}> inside <sheetPr> in ${partPath}`,
                    { path: partPath },
                );
            }
            lastOrder = order;
        }

        switch (child.name) {
            case 'tabColor':
                tabColor = readStyleColor(child, partPath, 'INVALID_WORKSHEET');
                break;
            case 'outlinePr':
                outlinePr = {
                    applyStyles: parseOptionalBool(
                        child.attr('applyStyles'),
                        'outlinePr',
                        'applyStyles',
                        partPath,
                    ),
                    summaryBelow: parseOptionalBool(
                        child.attr('summaryBelow'),
                        'outlinePr',
                        'summaryBelow',
                        partPath,
                    ),
                    summaryRight: parseOptionalBool(
                        child.attr('summaryRight'),
                        'outlinePr',
                        'summaryRight',
                        partPath,
                    ),
                    showOutlineSymbols: parseOptionalBool(
                        child.attr('showOutlineSymbols'),
                        'outlinePr',
                        'showOutlineSymbols',
                        partPath,
                    ),
                };
                break;
            case 'pageSetUpPr':
                pageSetUpPr = {
                    autoPageBreaks: parseOptionalBool(
                        child.attr('autoPageBreaks'),
                        'pageSetUpPr',
                        'autoPageBreaks',
                        partPath,
                    ),
                    fitToPage: parseOptionalBool(
                        child.attr('fitToPage'),
                        'pageSetUpPr',
                        'fitToPage',
                        partPath,
                    ),
                };
                break;
        }
    });

    return {
        syncHorizontal: parseOptionalBool(
            tag.attr('syncHorizontal'),
            'sheetPr',
            'syncHorizontal',
            partPath,
        ),
        syncVertical: parseOptionalBool(
            tag.attr('syncVertical'),
            'sheetPr',
            'syncVertical',
            partPath,
        ),
        syncRef: tag.attr('syncRef'),
        transitionEvaluation: parseOptionalBool(
            tag.attr('transitionEvaluation'),
            'sheetPr',
            'transitionEvaluation',
            partPath,
        ),
        transitionEntry: parseOptionalBool(
            tag.attr('transitionEntry'),
            'sheetPr',
            'transitionEntry',
            partPath,
        ),
        published: parseOptionalBool(tag.attr('published'), 'sheetPr', 'published', partPath),
        codeName: tag.attr('codeName'),
        filterMode: parseOptionalBool(tag.attr('filterMode'), 'sheetPr', 'filterMode', partPath),
        enableFormatConditionsCalculation: parseOptionalBool(
            tag.attr('enableFormatConditionsCalculation'),
            'sheetPr',
            'enableFormatConditionsCalculation',
            partPath,
        ),
        tabColor,
        outlinePr,
        pageSetUpPr,
    };
}

function parseOptionalBool(
    raw: string | undefined,
    elementName: string,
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
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
