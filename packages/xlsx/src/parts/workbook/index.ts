import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { getRelTagAttr, isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parsePositiveUnsignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readBookViews } from './book-views.js';
import type { WorkbookView } from './book-views.js';
import { readCalcPr } from './calc-pr.js';
import type { CalcPr } from './calc-pr.js';
import { readDefinedNames } from './defined-names.js';
import type { DefinedName } from './defined-names.js';

export type { WorkbookView, WorkbookVisibility } from './book-views.js';
export type { CalcMode, CalcPr, RefMode } from './calc-pr.js';
export type { DefinedName } from './defined-names.js';

/**
 * 工作表可见状态（ECMA-376 Part 1 §18.18.68 `ST_SheetState`）。
 * @public
 */
export type SheetState = 'visible' | 'hidden' | 'veryHidden';

/**
 * 工作簿级属性（对应 `<workbookPr>`，ECMA-376 Part 1 §18.2.28）。
 * @public
 */
export interface WorkbookPr {
    readonly date1904: boolean | undefined;
    readonly codeName: string | undefined;
    readonly defaultThemeVersion: number | undefined;
}

/**
 * `<sheets>` 中的单条 `<sheet>` 声明（ECMA-376 Part 1 §18.2.19）。
 * @public
 */
export interface WorkbookSheetRef {
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState | undefined;
    readonly rId: string;
}

/**
 * `xl/workbook.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.2.27）。
 * @public
 */
export interface WorkbookPart extends XmlPartModel {
    readonly workbookPr: WorkbookPr | undefined;
    readonly bookViews: readonly WorkbookView[];
    /** 忠实保留 `<sheets>` 中声明的全部 `<sheet>`（含 chartsheet / dialogsheet）。 */
    readonly sheets: readonly WorkbookSheetRef[];
    readonly definedNames: readonly DefinedName[];
    readonly calcPr: CalcPr | undefined;
}

/**
 * 通过 `XmlReader` 流式解析 `workbook.xml` Part 为忠实的 `WorkbookPart`。
 */
export function parseWorkbookPart(part: Part): WorkbookPart {
    const bytes = part.bytes();
    const partPath = part.path;
    let workbookPr: WorkbookPr | undefined;
    let bookViews: readonly WorkbookView[] | undefined;
    let sheets: readonly WorkbookSheetRef[] | undefined;
    let definedNames: readonly DefinedName[] | undefined;
    let calcPr: CalcPr | undefined;

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'workbook')) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Expected root element <workbook> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            if (child.name === 'workbookPr') {
                if (workbookPr !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Duplicate <workbookPr> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                workbookPr = readWorkbookPr(child, partPath);
            } else if (child.name === 'bookViews') {
                if (bookViews !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Duplicate <bookViews> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                bookViews = readBookViews(r, partPath);
            } else if (child.name === 'sheets') {
                if (sheets !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Duplicate <sheets> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                sheets = readSheets(r, partPath);
            } else if (child.name === 'definedNames') {
                if (definedNames !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Duplicate <definedNames> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                definedNames = readDefinedNames(r, partPath);
            } else if (child.name === 'calcPr') {
                if (calcPr !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Duplicate <calcPr> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                calcPr = readCalcPr(child, partPath);
            }
        });
    });

    return {
        path: partPath,
        rawPart: part,
        xmlDocument: createLazyXmlDocument(bytes),
        workbookPr,
        bookViews: bookViews ?? [],
        sheets: sheets ?? [],
        definedNames: definedNames ?? [],
        calcPr,
    };
}

function readWorkbookPr(tag: XmlStartTag, partPath: string): WorkbookPr {
    const rawDate1904 = tag.attr('date1904');
    let date1904: boolean | undefined;
    if (rawDate1904 !== undefined) {
        date1904 = parseXmlBoolean(rawDate1904);
        if (date1904 === undefined) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid boolean value ${JSON.stringify(rawDate1904)} for date1904`,
                { path: partPath },
            );
        }
    }

    const rawDefaultThemeVersion = tag.attr('defaultThemeVersion');
    let defaultThemeVersion: number | undefined;
    if (rawDefaultThemeVersion !== undefined) {
        defaultThemeVersion = parseUnsignedInt(rawDefaultThemeVersion);
        if (defaultThemeVersion === undefined) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid defaultThemeVersion ${JSON.stringify(rawDefaultThemeVersion)} on <workbookPr>`,
                { path: partPath },
            );
        }
    }

    return {
        date1904,
        codeName: tag.attr('codeName'),
        defaultThemeVersion,
    };
}

function readSheets(r: XmlReader, partPath: string): readonly WorkbookSheetRef[] {
    const out: WorkbookSheetRef[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'sheet')) {
            return;
        }
        out.push(readSheetRef(child, partPath));
    });
    return out;
}

function readSheetRef(tag: XmlStartTag, partPath: string): WorkbookSheetRef {
    const rawName = tag.attr('name');
    const rawSheetId = tag.attr('sheetId');
    const rId = getRelTagAttr(tag, 'id');

    if (!rawName || !rawSheetId || !rId) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            '<sheet> requires non-empty name, sheetId, and r:id attributes',
            { path: partPath },
        );
    }

    const name = decodeXstring(rawName);

    const sheetId = parsePositiveUnsignedInt(rawSheetId);
    if (sheetId === undefined) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid sheetId ${JSON.stringify(rawSheetId)} for sheet ${JSON.stringify(name)}`,
            { path: partPath },
        );
    }

    const rawState = tag.attr('state');
    let state: SheetState | undefined;
    if (rawState === undefined) {
        state = undefined;
    } else if (rawState === 'visible' || rawState === 'hidden' || rawState === 'veryHidden') {
        state = rawState;
    } else {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid sheet state ${JSON.stringify(rawState)} for sheet ${JSON.stringify(name)}`,
            { path: partPath },
        );
    }

    return { name, sheetId, state, rId };
}
