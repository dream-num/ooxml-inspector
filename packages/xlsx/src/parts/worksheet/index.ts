import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';

import {
    SPREADSHEET_STRICT_NS,
    getRelTagAttr,
    isSpreadsheetNs,
    isSpreadsheetTag,
} from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { xmlSpace } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readCustomViews } from '../shared/custom-views.js';
import { type DrawingHF, readDrawingHF } from '../shared/drawing-hf.js';
import { readRevisionUid } from '../shared/revision-uid.js';
import { readPhoneticPr } from '../shared/rich-text.js';
import type { PhoneticPr } from '../shared/rich-text.js';
import { readAutoFilter, readSortState } from './auto-filter.js';
import type { AutoFilter, SortState } from './auto-filter.js';
import { readCellWatches } from './cell-watches.js';
import type { CellWatch } from './cell-watches.js';
import { readCols } from './cols.js';
import type { Col } from './cols.js';
import { readConditionalFormatting } from './conditional-formatting.js';
import type { ConditionalFormatting } from './conditional-formatting.js';
import type { WorksheetControlEntry } from './controls.js';
import { type WorksheetCustomProperty, readCustomProperties } from './custom-properties.js';
import { type CustomSheetView, readCustomSheetView } from './custom-views.js';
import { readDataConsolidate } from './data-consolidate.js';
import type { DataConsolidate } from './data-consolidate.js';
import { readDataValidations } from './data-validations.js';
import type { DataValidations } from './data-validations.js';
import { readDimension } from './dimension.js';
import type { SheetDimension } from './dimension.js';
import { readWorksheetExtensions } from './extensions.js';
import type { WorksheetExtension } from './extensions.js';
import { readHeaderFooter } from './header-footer.js';
import type { HeaderFooter } from './header-footer.js';
import { readHyperlinks } from './hyperlinks.js';
import type { Hyperlink } from './hyperlinks.js';
import { readIgnoredErrors } from './ignored-errors.js';
import type { IgnoredError } from './ignored-errors.js';
import { readMergeCells } from './merge-cells.js';
import type { MergeCell } from './merge-cells.js';
import {
    checkOleOrder,
    isAlternateContent,
    readObjectAlternatives,
    readObjectList,
} from './object-alternatives.js';
import type { WorksheetOleObjectEntry } from './ole-objects.js';
import { readPageBreaks } from './page-breaks.js';
import type { PageBreaks } from './page-breaks.js';
import { readPageMargins, readPageSetup } from './page-setup.js';
import type { PageMargins, PageSetup } from './page-setup.js';
import { readPrintOptions } from './print-options.js';
import type { PrintOptions } from './print-options.js';
import { readProtectedRanges } from './protected-ranges.js';
import type { ProtectedRange } from './protected-ranges.js';
import { readScenarios } from './scenarios.js';
import type { Scenarios } from './scenarios.js';
import { readSheetCalcPr } from './sheet-calc-pr.js';
import type { SheetCalcPr } from './sheet-calc-pr.js';
import { readSheetData } from './sheet-data.js';
import type { Row } from './sheet-data.js';
import { readSheetFormatPr } from './sheet-format-pr.js';
import type { SheetFormatPr } from './sheet-format-pr.js';
import { readSheetPr } from './sheet-pr.js';
import type { SheetPr } from './sheet-pr.js';
import { readSheetProtection } from './sheet-protection.js';
import type { SheetProtection } from './sheet-protection.js';
import { readSheetViews } from './sheet-views.js';
import type { SheetView } from './sheet-views.js';
import { readTableParts } from './table-parts.js';
import type { TablePartRef } from './table-parts.js';

export type {
    AutoFilter,
    CalendarType,
    ColorFilter,
    CustomFilter,
    CustomFilters,
    DateGroupItem,
    DateTimeGrouping,
    DynamicFilter,
    DynamicFilterType,
    Filter,
    FilterColumn,
    FilterColumnAlternateContent,
    FilterColumnChoice,
    FilterColumnFallback,
    FilterEntry,
    FilterValuesAlternateContent,
    FilterValuesChoice,
    FilterValuesFallback,
    FilterOperator,
    Filters,
    IconFilter,
    IconSetType,
    SortBy,
    SortCondition,
    SortMethod,
    SortState,
    Top10Filter,
} from './auto-filter.js';
export type {
    WorksheetControl,
    WorksheetControlAlternateContent,
    WorksheetControlAlternateContentChoice,
    WorksheetControlAlternateContentFallback,
    WorksheetControlEntry,
    WorksheetControlPr,
} from './controls.js';
export type { WorksheetObjectAnchor } from './object-anchor.js';
export type {
    WorksheetObjectPr,
    WorksheetOleObject,
    WorksheetOleObjectEntry,
    WorksheetOleObjectAlternateContent,
    WorksheetOleObjectAlternateContentChoice,
    WorksheetOleObjectAlternateContentFallback,
} from './ole-objects.js';
export type { CellWatch } from './cell-watches.js';
export type { WorksheetCustomProperty } from './custom-properties.js';
export type { Col } from './cols.js';
export type {
    CfRule,
    CfRuleExtension,
    CfType,
    Cfvo,
    CfvoType,
    ColorScale,
    ConditionalFormatting,
    ConditionalFormattingOperator,
    DataBar,
    IconSet,
    TimePeriod,
    X14CfRuleIdExtension,
} from './conditional-formatting.js';
export type { CustomSheetView } from './custom-views.js';
export type {
    DataConsolidate,
    DataConsolidateFunction,
    DataRef,
    DataRefs,
} from './data-consolidate.js';
export type {
    DataValidation,
    DataValidationAlternateContent,
    DataValidationAlternateContentChoice,
    DataValidationErrorStyle,
    DataValidationFormulaBranch,
    DataValidationImeMode,
    DataValidationOperator,
    DataValidations,
    DataValidationType,
} from './data-validations.js';
export type { WorksheetExtension } from './extensions.js';
export type { XmSqref } from './x14-common.js';
export type {
    X14CfIcon,
    X14CfRule,
    X14Cfvo,
    X14ColorScale,
    X14ConditionalFormatting,
    X14ConditionalFormattingsExtension,
    X14DataBar,
    X14IconSet,
    X14IconSetType,
} from './x14-conditional-formatting.js';
export type { X14DataValidation, X14DataValidationsExtension } from './x14-data-validations.js';
export type {
    X14Sparkline,
    X14SparklineGroup,
    X14SparklineGroupsExtension,
} from './x14-sparklines.js';
export type { SheetDimension } from './dimension.js';
export type { HeaderFooter } from './header-footer.js';
export type { Hyperlink } from './hyperlinks.js';
export type { IgnoredError } from './ignored-errors.js';
export type { MergeCell } from './merge-cells.js';
export type { PageBreak, PageBreaks } from './page-breaks.js';
export type {
    CellCommentsPrint,
    PageMargins,
    PageOrder,
    PageOrientation,
    PageSetup,
    PrintError,
} from './page-setup.js';
export type { PrintOptions } from './print-options.js';
export type { ProtectedRange } from './protected-ranges.js';
export type { Scenario, ScenarioInputCell, Scenarios } from './scenarios.js';
export type { SheetCalcPr } from './sheet-calc-pr.js';
export type { Cell, CellFormula, CellType, FormulaType, Row } from './sheet-data.js';
export type { SheetFormatPr } from './sheet-format-pr.js';
export type { OutlinePr, PageSetUpPr, SheetPr } from './sheet-pr.js';
export type { SheetProtection } from './sheet-protection.js';
export type {
    Pane,
    PanePosition,
    PaneState,
    PivotSelection,
    Selection,
    SheetView,
    SheetViewType,
} from './sheet-views.js';
export type { TablePartRef } from './table-parts.js';

/**
 * 工作表关联 Part 关系指针（对应 `<drawing>`、`<legacyDrawing>`、`<legacyDrawingHF>`、`<picture>`）。
 * @public
 */
export interface WorksheetRelRef {
    readonly rId: string;
}

/**
 * `xl/worksheets/sheet*.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.3.1.99 `<worksheet>`）。
 * @public
 */
export interface WorksheetPart extends XmlPartModel {
    /** `xr:uid`，省略时为 `undefined`。 */
    readonly uid: string | undefined;
    readonly sheetPr: SheetPr | undefined;
    readonly dimension: SheetDimension | undefined;
    readonly sheetViews: readonly SheetView[];
    readonly sheetFormatPr: SheetFormatPr | undefined;
    readonly cols: readonly Col[];
    readonly rows: ReadonlyMap<number, Row>;
    readonly sheetCalcPr: SheetCalcPr | undefined;
    readonly sheetProtection: SheetProtection | undefined;
    readonly protectedRanges: readonly ProtectedRange[];
    readonly scenarios: Scenarios | undefined;
    readonly autoFilter: AutoFilter | undefined;
    readonly sortState: SortState | undefined;
    readonly dataConsolidate: DataConsolidate | undefined;
    readonly customSheetViews: readonly CustomSheetView[];
    readonly mergeCells: readonly MergeCell[];
    readonly phoneticPr: PhoneticPr | undefined;
    readonly conditionalFormattings: readonly ConditionalFormatting[];
    readonly dataValidations: DataValidations | undefined;
    readonly hyperlinks: readonly Hyperlink[];
    readonly printOptions: PrintOptions | undefined;
    readonly pageMargins: PageMargins | undefined;
    readonly pageSetup: PageSetup | undefined;
    readonly headerFooter: HeaderFooter | undefined;
    readonly rowBreaks: PageBreaks | undefined;
    readonly colBreaks: PageBreaks | undefined;
    /** 工作表声明的自定义属性，省略容器时为空数组。 */
    readonly customProperties: readonly WorksheetCustomProperty[];
    /** 按文件顺序保留监视项和重复引用，省略容器时为空数组。 */
    readonly cellWatches: readonly CellWatch[];
    readonly ignoredErrors: readonly IgnoredError[];
    readonly drawing: WorksheetRelRef | undefined;
    readonly legacyDrawing: WorksheetRelRef | undefined;
    readonly legacyDrawingHF: WorksheetRelRef | undefined;
    readonly drawingHF: DrawingHF | undefined;
    readonly picture: WorksheetRelRef | undefined;
    /** 按文件顺序保留 OLE 对象和兼容性分支。省略列表时为空数组。 */
    readonly oleObjects: readonly WorksheetOleObjectEntry[];
    readonly controls: readonly WorksheetControlEntry[];
    readonly tableParts: readonly TablePartRef[];
    readonly extLst: readonly WorksheetExtension[];
}

const AFTER_DRAWING_HF = new Set([
    'picture',
    'oleObjects',
    'controls',
    'webPublishItems',
    'tableParts',
    'extLst',
]);

// CT_Worksheet 中可排在 cellWatches 之后的元素。只检查与该容器的相对顺序。
const AFTER_CELL_WATCHES = new Set([
    'ignoredErrors',
    'smartTags',
    'drawing',
    'legacyDrawing',
    'legacyDrawingHF',
    'drawingHF',
    ...AFTER_DRAWING_HF,
]);

// 仅在出现 customSheetViews 时约束它与其他区块的相对位置。
const beforeCustomViews = new Set([
    'sheetPr',
    'dimension',
    'sheetViews',
    'sheetFormatPr',
    'cols',
    'sheetData',
    'sheetCalcPr',
    'sheetProtection',
    'protectedRanges',
    'scenarios',
    'autoFilter',
    'sortState',
    'dataConsolidate',
]);

// CT_Worksheet 中排在 dataConsolidate 之前的元素。仅检查合并计算的位置。
const beforeConsolidation = new Set([
    'sheetPr',
    'dimension',
    'sheetViews',
    'sheetFormatPr',
    'cols',
    'sheetData',
    'sheetCalcPr',
    'sheetProtection',
    'protectedRanges',
    'scenarios',
    'autoFilter',
    'sortState',
]);

// CT_Worksheet 中排在 scenarios 之前的元素。仅检查方案集合的位置。
const beforeScenarios = new Set([
    'sheetPr',
    'dimension',
    'sheetViews',
    'sheetFormatPr',
    'cols',
    'sheetData',
    'sheetCalcPr',
    'sheetProtection',
    'protectedRanges',
]);

/**
 * 通过 `XmlReader` 单遍流式解析工作表 Part 为忠实的 `WorksheetPart`。
 */
export function parseWorksheetPart(part: Part): WorksheetPart {
    return parseWorksheetPartWithVariant(part).worksheet;
}

/** 同步保留工作表根命名空间，供 Facade 选择兼容性分支。 */
export function parseWorksheetPartWithVariant(part: Part): {
    readonly worksheet: WorksheetPart;
    readonly namespace: string;
} {
    const bytes = part.bytes();
    const partPath = part.path;
    const ctx = new PartParseContext(partPath);

    let uid: string | undefined;
    let sheetPr: SheetPr | undefined;
    let dimension: SheetDimension | undefined;
    let sheetViews: readonly SheetView[] | undefined;
    let sheetFormatPr: SheetFormatPr | undefined;
    const cols: Col[] = [];
    let rows: ReadonlyMap<number, Row> | undefined;
    let sheetCalcPr: SheetCalcPr | undefined;
    let sheetProtection: SheetProtection | undefined;
    let protectedRanges: readonly ProtectedRange[] | undefined;
    let scenarios: Scenarios | undefined;
    let autoFilter: AutoFilter | undefined;
    let sortState: SortState | undefined;
    let dataConsolidate: DataConsolidate | undefined;
    let customSheetViews: readonly CustomSheetView[] | undefined;
    let mergeCells: readonly MergeCell[] | undefined;
    let phoneticPr: PhoneticPr | undefined;
    const conditionalFormattings: ConditionalFormatting[] = [];
    let dataValidations: DataValidations | undefined;
    let hyperlinks: readonly Hyperlink[] | undefined;
    let printOptions: PrintOptions | undefined;
    let pageMargins: PageMargins | undefined;
    let pageSetup: PageSetup | undefined;
    let headerFooter: HeaderFooter | undefined;
    let rowBreaks: PageBreaks | undefined;
    let colBreaks: PageBreaks | undefined;
    let customProperties: readonly WorksheetCustomProperty[] | undefined;
    let cellWatches: readonly CellWatch[] | undefined;
    let pastCellWatches = false;
    let ignoredErrors: readonly IgnoredError[] | undefined;
    let drawing: WorksheetRelRef | undefined;
    let legacyDrawing: WorksheetRelRef | undefined;
    let legacyDrawingHF: WorksheetRelRef | undefined;
    let drawingHF: DrawingHF | undefined;
    let picture: WorksheetRelRef | undefined;
    const oleObjects: WorksheetOleObjectEntry[] = [];
    const controls: WorksheetControlEntry[] = [];
    const objects = { controls, oleObjects, seenOleObjects: false, pastOleObjects: false };
    let hasDirectControls = false;
    let tableParts: readonly TablePartRef[] | undefined;
    let extLst: readonly WorksheetExtension[] | undefined;

    const namespace = readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const hostNs = root.namespace;
        if (!hostNs || !isSpreadsheetTag(root, 'worksheet')) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Expected root element <worksheet> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        uid = readRevisionUid(root, partPath, 'INVALID_WORKSHEET');
        let previousElement: string | undefined;
        let pastDrawingHF = false;
        let pastConsolidation = false;
        let pastScenarios = false;
        let pastCustomViews = false;
        r.readChildren((child) => {
            if (isAlternateContent(child)) {
                readObjectAlternatives(r, child, partPath, root.namespace, 'worksheet', objects);
                return;
            }
            if (!isSpreadsheetNs(child.namespace)) {
                return;
            }
            if (child.namespace === root.namespace) checkOleOrder(objects, child.name, partPath);
            if (AFTER_DRAWING_HF.has(child.name)) pastDrawingHF = true;
            else if (drawingHF !== undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Unexpected <${child.name}> after <drawingHF> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (AFTER_CELL_WATCHES.has(child.name)) {
                pastCellWatches = true;
            } else if (customProperties !== undefined && child.name !== 'cellWatches') {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Unexpected <${child.name}> after <customProperties> in ${partPath}`,
                    { path: partPath },
                );
            } else if (cellWatches !== undefined) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Unexpected <${child.name}> after <cellWatches> in ${partPath}`,
                    { path: partPath },
                );
            }
            const afterSheetData = previousElement === 'sheetData';
            previousElement = child.name;
            if (beforeCustomViews.has(child.name)) {
                if (customSheetViews !== undefined)
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Unexpected <${child.name}> after <customSheetViews> in ${partPath}`,
                        { path: partPath },
                    );
            } else if (child.name !== 'customSheetViews') pastCustomViews = true;
            if (beforeConsolidation.has(child.name)) {
                if (dataConsolidate !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Unexpected <${child.name}> after <dataConsolidate> in ${partPath}`,
                        { path: partPath },
                    );
                }
            } else if (child.name !== 'dataConsolidate') {
                pastConsolidation = true;
            }
            if (beforeScenarios.has(child.name)) {
                if (scenarios !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Unexpected <${child.name}> after <scenarios> in ${partPath}`,
                        { path: partPath },
                    );
                }
            } else if (child.name !== 'scenarios') {
                pastScenarios = true;
            }
            switch (child.name) {
                case 'sheetPr':
                    if (sheetPr !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sheetPr> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sheetPr = readSheetPr(r, child, partPath);
                    break;
                case 'dimension':
                    if (dimension !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <dimension> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    dimension = readDimension(child, partPath);
                    break;
                case 'sheetViews':
                    if (sheetViews !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sheetViews> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sheetViews = readSheetViews(r, partPath);
                    break;
                case 'sheetFormatPr':
                    if (sheetFormatPr !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sheetFormatPr> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sheetFormatPr = readSheetFormatPr(child, partPath);
                    break;
                case 'cols':
                    cols.push(...readCols(r, partPath));
                    break;
                case 'sheetData':
                    if (rows !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sheetData> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    rows = readSheetData(r, ctx, xmlSpace(child, xmlSpace(root)));
                    break;
                case 'sheetCalcPr':
                    if (sheetCalcPr !== undefined || !afterSheetData) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate or out-of-order <sheetCalcPr> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sheetCalcPr = readSheetCalcPr(r, child, partPath);
                    break;
                case 'sheetProtection':
                    if (sheetProtection !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sheetProtection> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sheetProtection = readSheetProtection(child, partPath);
                    break;
                case 'protectedRanges':
                    if (protectedRanges !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <protectedRanges> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    protectedRanges = readProtectedRanges(r, ctx);
                    break;
                case 'scenarios':
                    if (scenarios !== undefined || pastScenarios) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate or out-of-order <scenarios> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    scenarios = readScenarios(r, child, partPath);
                    break;
                case 'autoFilter':
                    if (autoFilter !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <autoFilter> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    autoFilter = readAutoFilter(r, child, partPath, 'INVALID_WORKSHEET', ctx);
                    break;
                case 'sortState':
                    if (sortState !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <sortState> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    sortState = readSortState(r, child, partPath, 'INVALID_WORKSHEET', ctx);
                    break;
                case 'dataConsolidate':
                    if (dataConsolidate !== undefined || pastConsolidation) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate or out-of-order <dataConsolidate> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    dataConsolidate = readDataConsolidate(r, child, partPath);
                    break;
                case 'customSheetViews':
                    if (customSheetViews !== undefined || pastCustomViews) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate or out-of-order <customSheetViews> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    customSheetViews = readCustomViews(r, child, partPath, 'worksheet', (view) =>
                        readCustomSheetView(r, view, partPath, ctx),
                    );
                    break;
                case 'mergeCells':
                    if (mergeCells !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <mergeCells> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    mergeCells = readMergeCells(r, partPath);
                    break;
                case 'phoneticPr':
                    if (phoneticPr !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <phoneticPr> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    phoneticPr = readPhoneticPr(child, partPath, 'INVALID_WORKSHEET');
                    break;
                case 'conditionalFormatting':
                    conditionalFormattings.push(readConditionalFormatting(r, child, ctx));
                    break;
                case 'dataValidations':
                    if (dataValidations !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <dataValidations> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    dataValidations = readDataValidations(r, child, ctx, hostNs);
                    break;
                case 'hyperlinks':
                    if (hyperlinks !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <hyperlinks> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    hyperlinks = readHyperlinks(r, partPath);
                    break;
                case 'printOptions':
                    if (printOptions !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <printOptions> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    printOptions = readPrintOptions(child, partPath);
                    break;
                case 'pageMargins':
                    if (pageMargins !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <pageMargins> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    pageMargins = readPageMargins(child, partPath);
                    break;
                case 'pageSetup':
                    if (pageSetup !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <pageSetup> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    pageSetup = readPageSetup(child, partPath, ctx);
                    break;
                case 'headerFooter':
                    if (headerFooter !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <headerFooter> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    headerFooter = readHeaderFooter(r, child, partPath);
                    break;
                case 'rowBreaks':
                    if (rowBreaks !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <rowBreaks> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    rowBreaks = readPageBreaks(r, child, partPath, 'rowBreaks');
                    break;
                case 'colBreaks':
                    if (colBreaks !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <colBreaks> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    colBreaks = readPageBreaks(r, child, partPath, 'colBreaks');
                    break;
                case 'customPr':
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Unexpected <customPr> outside <customProperties> in ${partPath}`,
                        { path: partPath },
                    );
                case 'customProperties':
                    if (
                        child.namespace !== root.namespace ||
                        rows === undefined ||
                        pastCellWatches ||
                        objects.controls.length > 0
                    )
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Misplaced <customProperties> or wrong namespace in ${partPath}`,
                            { path: partPath },
                        );
                    customProperties = readCustomProperties(r, root.namespace, partPath);
                    break;
                case 'cellWatch':
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Unexpected <cellWatch> outside <cellWatches> in ${partPath}`,
                        { path: partPath },
                    );
                case 'cellWatches':
                    if (rows === undefined || pastCellWatches) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Misplaced <cellWatches> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    cellWatches = readCellWatches(r, partPath);
                    break;
                case 'ignoredErrors':
                    if (ignoredErrors !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <ignoredErrors> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    ignoredErrors = readIgnoredErrors(r, ctx);
                    break;
                case 'drawing':
                    if (drawing !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <drawing> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    drawing = readWorksheetRelRef(child, partPath, false);
                    break;
                case 'legacyDrawing':
                    if (legacyDrawing !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <legacyDrawing> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    legacyDrawing = readWorksheetRelRef(child, partPath, true);
                    break;
                case 'legacyDrawingHF':
                    if (legacyDrawingHF !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <legacyDrawingHF> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    legacyDrawingHF = readWorksheetRelRef(child, partPath, true);
                    break;
                case 'drawingHF':
                    if (pastDrawingHF || child.namespace !== root.namespace)
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Invalid <drawingHF> position or namespace in ${partPath}`,
                            { path: partPath },
                        );
                    drawingHF = readDrawingHF(r, child, partPath, 'INVALID_WORKSHEET');
                    break;
                case 'picture':
                    if (picture !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <picture> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    picture = readWorksheetRelRef(child, partPath, false);
                    break;
                case 'oleObject':
                    if (child.namespace === root.namespace)
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Missing <oleObjects> around <oleObject> in ${partPath}`,
                            { path: partPath },
                        );
                    break;
                case 'oleObjects':
                    if (child.namespace !== root.namespace) break;
                    readObjectList(r, partPath, child.namespace, 'oleObject', objects);
                    break;
                case 'controls':
                    if (hasDirectControls) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <controls> in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    hasDirectControls = true;
                    readObjectList(r, partPath, child.namespace, 'control', objects);
                    break;
                case 'tableParts':
                    if (tableParts !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <tableParts> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    tableParts = readTableParts(r, child, partPath);
                    break;
                case 'extLst':
                    if (extLst !== undefined) {
                        throw new XlsxError(
                            'INVALID_WORKSHEET',
                            `Duplicate <extLst> element in ${partPath}`,
                            { path: partPath },
                        );
                    }
                    extLst = readWorksheetExtensions(r, ctx);
                    break;
            }
        });
        return hostNs;
    });

    const worksheet: WorksheetPart = {
        ...createXmlPartBase(part, bytes, ctx.diagnostics()),
        uid,
        sheetPr,
        dimension,
        sheetViews: sheetViews ?? [],
        sheetFormatPr,
        cols,
        rows: rows ?? new Map<number, Row>(),
        sheetCalcPr,
        sheetProtection,
        protectedRanges: protectedRanges ?? [],
        scenarios,
        autoFilter,
        sortState,
        dataConsolidate,
        customSheetViews: customSheetViews ?? [],
        mergeCells: mergeCells ?? [],
        phoneticPr,
        conditionalFormattings,
        dataValidations,
        hyperlinks: hyperlinks ?? [],
        printOptions,
        pageMargins,
        pageSetup,
        headerFooter,
        rowBreaks,
        colBreaks,
        customProperties: customProperties ?? [],
        cellWatches: cellWatches ?? [],
        ignoredErrors: ignoredErrors ?? [],
        drawing,
        legacyDrawing,
        legacyDrawingHF,
        drawingHF,
        picture,
        oleObjects,
        controls,
        tableParts: tableParts ?? [],
        extLst: extLst ?? [],
    };
    return { worksheet, namespace };
}

function readWorksheetRelRef(
    tag: XmlStartTag,
    partPath: string,
    transitionalOnly: boolean,
): WorksheetRelRef {
    if (transitionalOnly && tag.namespace === SPREADSHEET_STRICT_NS) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Legacy <${tag.name}> element is not allowed in Strict worksheet ${partPath}`,
            { path: partPath },
        );
    }
    const rId = getRelTagAttr(tag, 'id');
    if (rId === undefined || rId.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing required r:id on <${tag.name}> in ${partPath}`,
            { path: partPath },
        );
    }
    return { rId };
}
