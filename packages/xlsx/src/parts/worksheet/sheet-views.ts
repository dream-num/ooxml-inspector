import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_STRICT_NS,
    isSpreadsheetTag,
} from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readWithExtLst } from '../shared/ext-lst.js';
import { MC_NS } from '../shared/mce.js';
import { type PivotArea, pivotAxis, readPivotArea } from '../shared/pivot-area.js';
import { invalid, optional, xmlToken } from '../shared/pivot-attributes.js';

/**
 * 工作表视图模式枚举（`ST_SheetViewType`，ECMA-376 Part 1 §18.18.69）。
 * @public
 */
export type SheetViewType = 'normal' | 'pageBreakPreview' | 'pageLayout';

/**
 * 窗格方位枚举（`ST_Pane`，ECMA-376 Part 1 §18.18.52）。
 * @public
 */
export type PanePosition = 'bottomRight' | 'topRight' | 'bottomLeft' | 'topLeft';

/**
 * 窗格冻结/拆分状态枚举（`ST_PaneState`，ECMA-376 Part 1 §18.18.53）。
 * @public
 */
export type PaneState = 'split' | 'frozen' | 'frozenSplit';

/**
 * 视图冻结/拆分窗格定义（对应 `<pane>`，ECMA-376 Part 1 §18.3.1.66）。
 * @public
 */
export interface Pane {
    readonly xSplit: number | undefined;
    readonly ySplit: number | undefined;
    readonly topLeftCell: string | undefined;
    readonly activePane: PanePosition | undefined;
    readonly state: PaneState | undefined;
}

/**
 * 视图选区定义（对应 `<selection>`，ECMA-376 Part 1 §18.3.1.78）。
 * @public
 */
export interface Selection {
    readonly pane: PanePosition | undefined;
    readonly activeCell: string | undefined;
    readonly activeCellId: number | undefined;
    readonly sqref: string | undefined;
}

/**
 * 透视表结构选区（ECMA-376 Part 1 §18.3.1.69）。保留原始窗格和索引，不解析目标透视表。
 * @public
 */
export interface PivotSelection {
    readonly pane: PanePosition | undefined;
    readonly showHeader: boolean | undefined;
    readonly label: boolean | undefined;
    readonly data: boolean | undefined;
    readonly extendable: boolean | undefined;
    readonly count: number | undefined;
    readonly axis: PivotArea['axis'];
    readonly dimension: number | undefined;
    readonly start: number | undefined;
    readonly min: number | undefined;
    readonly max: number | undefined;
    readonly activeRow: number | undefined;
    readonly activeCol: number | undefined;
    readonly previousRow: number | undefined;
    readonly previousCol: number | undefined;
    readonly click: number | undefined;
    readonly rId: string | undefined;
    /** 区域只有替代分支时为 undefined，分支见工作表 XML Tree。 */
    readonly pivotArea: PivotArea | undefined;
}

/**
 * 工作表视图定义（对应 `<sheetView>`，ECMA-376 Part 1 §18.3.1.87）。
 * @public
 */
export interface SheetView {
    readonly workbookViewId: number;
    readonly windowProtection: boolean | undefined;
    readonly showFormulas: boolean | undefined;
    readonly showGridLines: boolean | undefined;
    readonly showRowColHeaders: boolean | undefined;
    readonly showZeros: boolean | undefined;
    readonly rightToLeft: boolean | undefined;
    readonly tabSelected: boolean | undefined;
    readonly showRuler: boolean | undefined;
    readonly showOutlineSymbols: boolean | undefined;
    readonly defaultGridColor: boolean | undefined;
    readonly showWhiteSpace: boolean | undefined;
    readonly view: SheetViewType | undefined;
    readonly topLeftCell: string | undefined;
    readonly colorId: number | undefined;
    readonly zoomScale: number | undefined;
    readonly zoomScaleNormal: number | undefined;
    readonly zoomScaleSheetLayoutView: number | undefined;
    readonly zoomScalePageLayoutView: number | undefined;
    readonly pane: Pane | undefined;
    readonly selections: readonly Selection[];
    readonly pivotSelections: readonly PivotSelection[];
    readonly extLst: readonly UnknownExtension[];
}

const SHEET_VIEW_TYPES = new Set<string>(['normal', 'pageBreakPreview', 'pageLayout']);
const PANE_POSITIONS = new Set<string>(['bottomRight', 'topRight', 'bottomLeft', 'topLeft']);
const PANE_STATES = new Set<string>(['split', 'frozen', 'frozenSplit']);

/**
 * 流式读取 `<sheetViews>` 容器节点下的全部 `<sheetView>` 子元素。
 */
export function readSheetViews(r: XmlReader, partPath: string): readonly SheetView[] {
    const views: SheetView[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'sheetView')) {
            return;
        }
        views.push(readSheetView(r, child, partPath));
    });
    if (views.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<sheetViews> requires at least one <sheetView> child in ${partPath}`,
            { path: partPath },
        );
    }
    return views;
}

function readSheetView(r: XmlReader, tag: XmlStartTag, partPath: string): SheetView {
    const rawWbViewId = tag.attr('workbookViewId');
    const workbookViewId = rawWbViewId !== undefined ? parseUnsignedInt(rawWbViewId) : undefined;
    if (workbookViewId === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid or missing workbookViewId ${JSON.stringify(rawWbViewId)} on <sheetView> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawView = tag.attr('view');
    let view: SheetViewType | undefined;
    if (rawView !== undefined) {
        if (!SHEET_VIEW_TYPES.has(rawView)) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid view ${JSON.stringify(rawView)} on <sheetView> in ${partPath}`,
                { path: partPath },
            );
        }
        view = rawView as SheetViewType;
    }

    let pane: Pane | undefined;
    const selections: Selection[] = [];
    const pivotSelections: PivotSelection[] = [];

    const extLst = readWithExtLst(r, partPath, 'INVALID_WORKSHEET', tag, (child) => {
        switch (child.name) {
            case 'pane':
                if (pane !== undefined) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Duplicate <pane> inside <sheetView> in ${partPath}`,
                        { path: partPath },
                    );
                }
                if (selections.length > 0 || pivotSelections.length > 0) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Invalid element order: <pane> must precede selections inside <sheetView> in ${partPath}`,
                        { path: partPath },
                    );
                }
                pane = readPane(child, partPath);
                break;
            case 'pivotSelection':
                if (pivotSelections.length >= 4)
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Too many <pivotSelection> elements inside <sheetView> in ${partPath}`,
                        { path: partPath },
                    );
                pivotSelections.push(readPivotSelection(r, child, partPath));
                break;
            case 'selection':
                if (pivotSelections.length)
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Unexpected <selection> after <pivotSelection> in ${partPath}`,
                        { path: partPath },
                    );
                if (selections.length >= 4) {
                    throw new XlsxError(
                        'INVALID_WORKSHEET',
                        `Too many <selection> elements inside <sheetView> in ${partPath}`,
                        { path: partPath },
                    );
                }
                selections.push(readSelection(child, partPath));
                break;
        }
    });

    return {
        workbookViewId,
        windowProtection: parseOptionalBool(
            tag.attr('windowProtection'),
            'sheetView',
            'windowProtection',
            partPath,
        ),
        showFormulas: parseOptionalBool(
            tag.attr('showFormulas'),
            'sheetView',
            'showFormulas',
            partPath,
        ),
        showGridLines: parseOptionalBool(
            tag.attr('showGridLines'),
            'sheetView',
            'showGridLines',
            partPath,
        ),
        showRowColHeaders: parseOptionalBool(
            tag.attr('showRowColHeaders'),
            'sheetView',
            'showRowColHeaders',
            partPath,
        ),
        showZeros: parseOptionalBool(tag.attr('showZeros'), 'sheetView', 'showZeros', partPath),
        rightToLeft: parseOptionalBool(
            tag.attr('rightToLeft'),
            'sheetView',
            'rightToLeft',
            partPath,
        ),
        tabSelected: parseOptionalBool(
            tag.attr('tabSelected'),
            'sheetView',
            'tabSelected',
            partPath,
        ),
        showRuler: parseOptionalBool(tag.attr('showRuler'), 'sheetView', 'showRuler', partPath),
        showOutlineSymbols: parseOptionalBool(
            tag.attr('showOutlineSymbols'),
            'sheetView',
            'showOutlineSymbols',
            partPath,
        ),
        defaultGridColor: parseOptionalBool(
            tag.attr('defaultGridColor'),
            'sheetView',
            'defaultGridColor',
            partPath,
        ),
        showWhiteSpace: parseOptionalBool(
            tag.attr('showWhiteSpace'),
            'sheetView',
            'showWhiteSpace',
            partPath,
        ),
        view,
        topLeftCell: tag.attr('topLeftCell'),
        colorId: parseOptionalUint(tag.attr('colorId'), 'sheetView', 'colorId', partPath),
        zoomScale: parseOptionalUint(tag.attr('zoomScale'), 'sheetView', 'zoomScale', partPath),
        zoomScaleNormal: parseOptionalUint(
            tag.attr('zoomScaleNormal'),
            'sheetView',
            'zoomScaleNormal',
            partPath,
        ),
        zoomScaleSheetLayoutView: parseOptionalUint(
            tag.attr('zoomScaleSheetLayoutView'),
            'sheetView',
            'zoomScaleSheetLayoutView',
            partPath,
        ),
        zoomScalePageLayoutView: parseOptionalUint(
            tag.attr('zoomScalePageLayoutView'),
            'sheetView',
            'zoomScalePageLayoutView',
            partPath,
        ),
        pane,
        selections,
        pivotSelections,
        extLst,
    };
}

export function readPane(tag: XmlStartTag, partPath: string): Pane {
    const rawActivePane = tag.attr('activePane');
    const activePane = rawActivePane === undefined ? undefined : panePosition(rawActivePane);
    if (rawActivePane !== undefined && activePane === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid activePane ${JSON.stringify(rawActivePane)} on <pane> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawState = tag.attr('state');
    let state: PaneState | undefined;
    if (rawState !== undefined) {
        if (!PANE_STATES.has(rawState)) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid state ${JSON.stringify(rawState)} on <pane> in ${partPath}`,
                { path: partPath },
            );
        }
        state = rawState as PaneState;
    }

    return {
        xSplit: parseOptionalDouble(tag.attr('xSplit'), 'xSplit', partPath),
        ySplit: parseOptionalDouble(tag.attr('ySplit'), 'ySplit', partPath),
        topLeftCell: tag.attr('topLeftCell'),
        activePane,
        state,
    };
}

export function readSelection(tag: XmlStartTag, partPath: string): Selection {
    const rawPane = tag.attr('pane');
    const pane = rawPane === undefined ? undefined : panePosition(rawPane);
    if (rawPane !== undefined && pane === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid pane ${JSON.stringify(rawPane)} on <selection> in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        pane,
        activeCell: tag.attr('activeCell'),
        activeCellId: parseOptionalUint(
            tag.attr('activeCellId'),
            'selection',
            'activeCellId',
            partPath,
        ),
        sqref: tag.attr('sqref'),
    };
}

function panePosition(raw: string): PanePosition | undefined {
    return PANE_POSITIONS.has(raw) ? (raw as PanePosition) : undefined;
}

const unsigned = xmlToken((v) => (/^-0+$/.test(v) ? 0 : parseUnsignedInt(v)));
const boolean = xmlToken(parseXmlBoolean);

function readPivotSelection(r: XmlReader, tag: XmlStartTag, path: string): PivotSelection {
    const code = 'INVALID_WORKSHEET';
    const uint = (name: string) => optional(tag, path, name, unsigned, code);
    const bool = (name: string) => optional(tag, path, name, boolean, code);
    const strict = tag.namespace === SPREADSHEET_STRICT_NS;
    if (tag.attr('id', strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS) !== undefined)
        throw invalid(path, 'Mismatched r:id namespace on <pivotSelection>', code);
    const attrs = {
        pane: optional(tag, path, 'pane', panePosition, code),
        showHeader: bool('showHeader'),
        label: bool('label'),
        data: bool('data'),
        extendable: bool('extendable'),
        count: uint('count'),
        axis: optional(tag, path, 'axis', pivotAxis, code),
        dimension: uint('dimension'),
        start: uint('start'),
        min: uint('min'),
        max: uint('max'),
        activeRow: uint('activeRow'),
        activeCol: uint('activeCol'),
        previousRow: uint('previousRow'),
        previousCol: uint('previousCol'),
        click: uint('click'),
        rId: tag.attr('id', strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS),
    };
    if (attrs.label && attrs.data)
        throw invalid(path, 'Conflicting label and data on <pivotSelection>', code);
    let pivotArea: PivotArea | undefined;
    let alternate = false;
    r.readChildren((child) => {
        if (child.namespace === MC_NS && child.name === 'AlternateContent') {
            alternate = true;
            return;
        }
        if (child.namespace && child.namespace !== tag.namespace) return;
        if (pivotArea || child.namespace !== tag.namespace || child.name !== 'pivotArea')
            throw invalid(path, 'Expected one <pivotArea> in <pivotSelection>', code);
        pivotArea = readPivotArea(r, child, path, code);
    });
    if (!pivotArea && !alternate)
        throw invalid(path, 'Missing <pivotArea> in <pivotSelection>', code);
    return { ...attrs, pivotArea };
}

function parseOptionalDouble(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlDouble(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <pane> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalUint(
    raw: string | undefined,
    elementName: string,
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
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elementName}> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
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
