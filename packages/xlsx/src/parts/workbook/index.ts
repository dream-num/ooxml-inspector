import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { getRelTagAttr, isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import {
    parsePositiveUnsignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readCustomViews } from '../shared/custom-views.js';
import { readBookViews } from './book-views.js';
import type { WorkbookView } from './book-views.js';
import { readCalcPr } from './calc-pr.js';
import type { CalcPr } from './calc-pr.js';
import { type CustomWorkbookView, readCustomWorkbookView } from './custom-views.js';
import {
    type FileRecoveryPr,
    type FunctionGroups,
    readConformance,
    readFileRecoveryPr,
    readFunctionGroups,
    readOleSize,
} from './declarations.js';
import { readDefinedNames } from './defined-names.js';
import type { DefinedName } from './defined-names.js';
import { readWorkbookExtensions } from './extensions.js';
import type { WorkbookExtension } from './extensions.js';
import { readExternalReferences } from './external-references.js';
import type { ExternalReferenceRef } from './external-references.js';
import { readFileSharing } from './file-sharing.js';
import type { FileSharing } from './file-sharing.js';
import { readFileVersion } from './file-version.js';
import type { FileVersion } from './file-version.js';
import { readPivotCaches } from './pivot-caches.js';
import type { PivotCacheRef } from './pivot-caches.js';
import { readWorkbookProtection } from './workbook-protection.js';
import type { WorkbookProtection } from './workbook-protection.js';

export type { WorkbookView, WorkbookVisibility } from './book-views.js';
export type { CalcMode, CalcPr, RefMode } from './calc-pr.js';
export type { CustomWorkbookView } from './custom-views.js';
export type { FileRecoveryPr, FunctionGroups } from './declarations.js';
export type { DefinedName } from './defined-names.js';
export type { CalcFeaturesExtension, WorkbookExtension } from './extensions.js';
export type { ExternalReferenceRef } from './external-references.js';
export type { FileSharing } from './file-sharing.js';
export type { FileVersion } from './file-version.js';
export type {
    PivotCacheRef,
    X14PivotCachesExtension,
    X15PivotCachesExtension,
} from './pivot-caches.js';
export type { X15PivotTableReferencesExtension } from './pivot-table-references.js';
export type {
    X14WorkbookPrExtension,
    X15WorkbookPrExtension,
    WorkbookCompatibilityVersionExtension,
} from './property-extensions.js';
export type { WorkbookProtection } from './workbook-protection.js';

/**
 * 工作表可见状态（ECMA-376 Part 1 §18.18.68 `ST_SheetState`）。
 * @public
 */
export type SheetState = 'visible' | 'hidden' | 'veryHidden';

/**
 * 工作簿对象显示模式枚举（`ST_Objects`，ECMA-376 Part 1 §18.18.48）。
 * @public
 */
export type WorkbookObjects = 'all' | 'placeholders' | 'none';

/**
 * 工作簿外部链接更新策略枚举（`ST_UpdateLinks`，ECMA-376 Part 1 §18.18.87）。
 * @public
 */
export type UpdateLinks = 'userSet' | 'never' | 'always';

/**
 * 工作簿级属性（对应 `<workbookPr>`，ECMA-376 Part 1 §18.2.28）。
 * @public
 */
export interface WorkbookPr {
    readonly date1904: boolean | undefined;
    readonly showObjects: WorkbookObjects | undefined;
    readonly showBorderUnselectedTables: boolean | undefined;
    readonly filterPrivacy: boolean | undefined;
    readonly promptedSolutions: boolean | undefined;
    readonly showInkAnnotation: boolean | undefined;
    readonly backupFile: boolean | undefined;
    readonly saveExternalLinkValues: boolean | undefined;
    readonly updateLinks: UpdateLinks | undefined;
    readonly codeName: string | undefined;
    readonly hidePivotFieldList: boolean | undefined;
    readonly showPivotChartFilter: boolean | undefined;
    readonly allowRefreshQuery: boolean | undefined;
    readonly publishItems: boolean | undefined;
    readonly checkCompatibility: boolean | undefined;
    readonly autoCompressPictures: boolean | undefined;
    readonly refreshAllConnections: boolean | undefined;
    readonly defaultThemeVersion: number | undefined;
}

/**
 * `<sheets>` 中的单条 `<sheet>` 声明（ECMA-376 Part 1 §18.2.19）。
 * @public
 */
export interface WorkbookSheetRef {
    readonly name: string;
    readonly sheetId: number;
    /** 非标准的 show 返回 undefined，原文见工作簿 Part 的 INVALID_VALUE 诊断。 */
    readonly state: SheetState | undefined;
    /** 显式空字符串保留原值，并在工作簿 Part 记录 INVALID_VALUE。 */
    readonly rId: string;
}

/**
 * `xl/workbook.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.2.27）。
 * @public
 */
export interface WorkbookPart extends XmlPartModel {
    /** 仅保留显式声明，不从 XML 命名空间推导。 */
    readonly conformance: 'strict' | 'transitional' | undefined;
    readonly fileVersion: FileVersion | undefined;
    readonly fileSharing: FileSharing | undefined;
    readonly workbookPr: WorkbookPr | undefined;
    readonly workbookProtection: WorkbookProtection | undefined;
    readonly bookViews: readonly WorkbookView[];
    /** 忠实保留 `<sheets>` 中声明的全部 `<sheet>`（含 chartsheet / dialogsheet）。 */
    readonly sheets: readonly WorkbookSheetRef[];
    readonly functionGroups: FunctionGroups | undefined;
    readonly externalReferences: readonly ExternalReferenceRef[];
    readonly definedNames: readonly DefinedName[];
    readonly calcPr: CalcPr | undefined;
    /** 工作簿作为嵌入对象时的显示区域，保留引用原文。 */
    readonly oleSize: { readonly ref: string } | undefined;
    readonly customWorkbookViews: readonly CustomWorkbookView[];
    /** 仅含标准 pivotCaches 中的有序引用，省略时为空数组。x14 和 x15 引用保留在 extLst 中。 */
    readonly pivotCaches: readonly PivotCacheRef[];
    readonly fileRecoveryPr: readonly FileRecoveryPr[];
    readonly extLst: readonly WorkbookExtension[];
}

const WORKBOOK_OBJECTS = new Set<string>(['all', 'placeholders', 'none']);
const UPDATE_LINKS_VALUES = new Set<string>(['userSet', 'never', 'always']);

// CT_Workbook 子元素顺序。各区块仅检查与自身相关的位置，不全局收紧旧区块的校验。
const sectionOrder = [
    'fileVersion',
    'fileSharing',
    'workbookPr',
    'workbookProtection',
    'bookViews',
    'sheets',
    'functionGroups',
    'externalReferences',
    'definedNames',
    'calcPr',
    'oleSize',
    'customWorkbookViews',
    'pivotCaches',
    'smartTagPr',
    'smartTagTypes',
    'webPublishing',
    'fileRecoveryPr',
    'webPublishObjects',
    'extLst',
];
const customViewsIndex = sectionOrder.indexOf('customWorkbookViews');

/**
 * 通过 `XmlReader` 流式解析 `workbook.xml` Part 为忠实的 `WorkbookPart`。
 */
export function parseWorkbookPart(part: Part): WorkbookPart {
    const bytes = part.bytes();
    const partPath = part.path;
    const ctx = new PartParseContext(partPath);
    let conformance: WorkbookPart['conformance'];
    let functionGroups: FunctionGroups | undefined;
    let oleSize: WorkbookPart['oleSize'];
    const fileRecoveryPr: FileRecoveryPr[] = [];
    let fileVersion: FileVersion | undefined;
    let fileSharing: FileSharing | undefined;
    let workbookPr: WorkbookPr | undefined;
    let workbookProtection: WorkbookProtection | undefined;
    let bookViews: readonly WorkbookView[] | undefined;
    let sheets: readonly WorkbookSheetRef[] | undefined;
    let externalReferences: readonly ExternalReferenceRef[] | undefined;
    let definedNames: readonly DefinedName[] | undefined;
    let calcPr: CalcPr | undefined;
    let customWorkbookViews: readonly CustomWorkbookView[] | undefined;
    // 标准、x14 和 x15 的 pivotCaches 共用标识集合，时间线引用单独校验。
    const pivotCacheIds = new Set<number>();
    let pivotCaches: readonly PivotCacheRef[] | undefined;
    let extLst: WorkbookPart['extLst'] | undefined;

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'workbook')) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Expected root element <workbook> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        conformance = readConformance(root, partPath);
        let highestSection = -1;
        let minimumSection = -1;
        let pastFileSharing = false;
        let pastCustomViews = false;
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            const boundsOtherSections =
                child.name === 'functionGroups' ||
                child.name === 'oleSize' ||
                child.name === 'fileRecoveryPr';
            if (boundsOtherSections && child.namespace !== root.namespace) return;
            const section = sectionOrder.indexOf(child.name);
            if (section >= 0) {
                if (section < minimumSection || (boundsOtherSections && section < highestSection)) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Out-of-order <${child.name}> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (boundsOtherSections) minimumSection = section;
                highestSection = Math.max(section, highestSection);
            }
            // CT_Workbook 中仅 fileVersion 可以排在 fileSharing 之前。
            if (child.name !== 'fileVersion' && child.name !== 'fileSharing') {
                pastFileSharing = true;
            }
            if (section >= 0 && section < customViewsIndex) {
                if (customWorkbookViews !== undefined)
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Unexpected <${child.name}> after <customWorkbookViews> in ${partPath}`,
                        { path: partPath },
                    );
            } else if (child.name !== 'customWorkbookViews') pastCustomViews = true;
            switch (child.name) {
                case 'fileVersion':
                    if (fileSharing !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Unexpected <fileVersion> after <fileSharing> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    if (fileVersion !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <fileVersion> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    fileVersion = readFileVersion(child, partPath);
                    break;
                case 'fileSharing':
                    if (fileSharing !== undefined || pastFileSharing) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate or out-of-order <fileSharing> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    fileSharing = readFileSharing(r, child, partPath);
                    break;
                case 'workbookPr':
                    if (workbookPr !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <workbookPr> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    workbookPr = readWorkbookPr(child, partPath);
                    break;
                case 'workbookProtection':
                    if (workbookProtection !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <workbookProtection> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    workbookProtection = readWorkbookProtection(child, partPath);
                    break;
                case 'bookViews':
                    if (bookViews !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <bookViews> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    bookViews = readBookViews(r, ctx);
                    break;
                case 'sheets':
                    if (sheets !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <sheets> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sheets = readSheets(r, ctx);
                    break;
                case 'functionGroups':
                    if (functionGroups)
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <functionGroups> in ${partPath}`,
                            { path: partPath },
                        );
                    functionGroups = readFunctionGroups(r, child, partPath);
                    break;
                case 'externalReferences':
                    if (externalReferences !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <externalReferences> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    externalReferences = readExternalReferences(r, partPath);
                    break;
                case 'definedNames':
                    if (definedNames !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <definedNames> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    definedNames = readDefinedNames(r, partPath);
                    break;
                case 'calcPr':
                    if (calcPr !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <calcPr> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    calcPr = readCalcPr(child, partPath);
                    break;
                case 'oleSize':
                    if (oleSize)
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <oleSize> in ${partPath}`,
                            { path: partPath },
                        );
                    oleSize = readOleSize(r, child, partPath);
                    break;
                case 'customWorkbookViews':
                    if (customWorkbookViews !== undefined || pastCustomViews) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate or out-of-order <customWorkbookViews> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    customWorkbookViews = readCustomViews(r, child, partPath, 'workbook', (view) =>
                        readCustomWorkbookView(r, view, partPath),
                    );
                    break;
                case 'pivotCaches':
                    if (pivotCaches !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <pivotCaches> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    pivotCaches = readPivotCaches(r, partPath, pivotCacheIds);
                    break;
                case 'fileRecoveryPr':
                    fileRecoveryPr.push(readFileRecoveryPr(r, child, partPath));
                    break;
                case 'extLst':
                    if (extLst !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKBOOK',
                            `Duplicate <extLst> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    extLst = readWorkbookExtensions(r, partPath, pivotCacheIds);
                    break;
            }
        });
    });

    return {
        ...createXmlPartBase(part, bytes, ctx.diagnostics()),
        conformance,
        fileVersion,
        fileSharing,
        workbookPr,
        workbookProtection,
        bookViews: bookViews ?? [],
        sheets: sheets ?? [],
        functionGroups,
        externalReferences: externalReferences ?? [],
        definedNames: definedNames ?? [],
        calcPr,
        oleSize,
        customWorkbookViews: customWorkbookViews ?? [],
        pivotCaches: pivotCaches ?? [],
        fileRecoveryPr,
        extLst: extLst ?? [],
    };
}

function readWorkbookPr(tag: XmlStartTag, partPath: string): WorkbookPr {
    const rawShowObjects = tag.attr('showObjects');
    let showObjects: WorkbookObjects | undefined;
    if (rawShowObjects !== undefined) {
        if (!WORKBOOK_OBJECTS.has(rawShowObjects)) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid showObjects ${JSON.stringify(rawShowObjects)} on <workbookPr>`,
                { path: partPath },
            );
        }
        showObjects = rawShowObjects as WorkbookObjects;
    }

    const rawUpdateLinks = tag.attr('updateLinks');
    let updateLinks: UpdateLinks | undefined;
    if (rawUpdateLinks !== undefined) {
        if (!UPDATE_LINKS_VALUES.has(rawUpdateLinks)) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Invalid updateLinks ${JSON.stringify(rawUpdateLinks)} on <workbookPr>`,
                { path: partPath },
            );
        }
        updateLinks = rawUpdateLinks as UpdateLinks;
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
        date1904: parseWorkbookPrBool(tag.attr('date1904'), 'date1904', partPath),
        showObjects,
        showBorderUnselectedTables: parseWorkbookPrBool(
            tag.attr('showBorderUnselectedTables'),
            'showBorderUnselectedTables',
            partPath,
        ),
        filterPrivacy: parseWorkbookPrBool(tag.attr('filterPrivacy'), 'filterPrivacy', partPath),
        promptedSolutions: parseWorkbookPrBool(
            tag.attr('promptedSolutions'),
            'promptedSolutions',
            partPath,
        ),
        showInkAnnotation: parseWorkbookPrBool(
            tag.attr('showInkAnnotation'),
            'showInkAnnotation',
            partPath,
        ),
        backupFile: parseWorkbookPrBool(tag.attr('backupFile'), 'backupFile', partPath),
        saveExternalLinkValues: parseWorkbookPrBool(
            tag.attr('saveExternalLinkValues'),
            'saveExternalLinkValues',
            partPath,
        ),
        updateLinks,
        codeName: tag.attr('codeName'),
        hidePivotFieldList: parseWorkbookPrBool(
            tag.attr('hidePivotFieldList'),
            'hidePivotFieldList',
            partPath,
        ),
        showPivotChartFilter: parseWorkbookPrBool(
            tag.attr('showPivotChartFilter'),
            'showPivotChartFilter',
            partPath,
        ),
        allowRefreshQuery: parseWorkbookPrBool(
            tag.attr('allowRefreshQuery'),
            'allowRefreshQuery',
            partPath,
        ),
        publishItems: parseWorkbookPrBool(tag.attr('publishItems'), 'publishItems', partPath),
        checkCompatibility: parseWorkbookPrBool(
            tag.attr('checkCompatibility'),
            'checkCompatibility',
            partPath,
        ),
        autoCompressPictures: parseWorkbookPrBool(
            tag.attr('autoCompressPictures'),
            'autoCompressPictures',
            partPath,
        ),
        refreshAllConnections: parseWorkbookPrBool(
            tag.attr('refreshAllConnections'),
            'refreshAllConnections',
            partPath,
        ),
        defaultThemeVersion,
    };
}

function parseWorkbookPrBool(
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
            `Invalid boolean value ${JSON.stringify(raw)} for ${attrName}`,
            { path: partPath },
        );
    }
    return parsed;
}

function readSheets(r: XmlReader, ctx: PartParseContext): readonly WorkbookSheetRef[] {
    const out: WorkbookSheetRef[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'sheet')) {
            return;
        }
        out.push(readSheetRef(child, ctx));
    });
    return out;
}

function readSheetRef(tag: XmlStartTag, ctx: PartParseContext): WorkbookSheetRef {
    const partPath = ctx.path;
    const rawName = tag.attr('name');
    const rawSheetId = tag.attr('sheetId');
    const rId = getRelTagAttr(tag, 'id');

    if (!rawName || !rawSheetId || rId === undefined) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            '<sheet> requires non-empty name and sheetId attributes and an r:id attribute',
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

    if (rId === '') {
        ctx.warn('INVALID_VALUE', `Empty r:id on sheet ${JSON.stringify(name)}`, {
            element: 'sheet',
            attribute: 'id',
            rawValue: rId,
        });
    }

    const rawState = tag.attr('state');
    let state: SheetState | undefined;
    if (rawState === undefined) {
        state = undefined;
    } else if (rawState === 'visible' || rawState === 'hidden' || rawState === 'veryHidden') {
        state = rawState;
    } else if (rawState === 'show') {
        ctx.warn('INVALID_VALUE', 'Invalid state on <sheet>', {
            element: 'sheet',
            attribute: 'state',
            rawValue: rawState,
        });
        state = undefined;
    } else {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid sheet state ${JSON.stringify(rawState)} for sheet ${JSON.stringify(name)}`,
            { path: partPath },
        );
    }

    return { name, sheetId, state, rId };
}
